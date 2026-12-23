import EventKit
import Foundation

struct CalendarMirrorSummary {
    let lastSync: Date
    let count: Int
}

// A rolling window moves on each refresh. Query overlapping ranges only once.
func calendarQueryWindows(_ ranges: [DateInterval]) -> [DateInterval] {
    var windows = [DateInterval]()
    for next in ranges.sorted(by: { $0.start < $1.start }) {
        // EventKit truncates queries beyond four years, including our padding.
        if let prior = windows.last, prior.intersects(next),
           max(prior.end, next.end).timeIntervalSince(prior.start) <= (4 * 365 - 4) * 86_400 {
            windows[windows.count - 1] = DateInterval(start: prior.start, end: max(prior.end, next.end))
        } else {
            windows.append(next)
        }
    }
    return windows
}

struct OutlookReminder: Codable, Equatable {
    // An absent reminder object means Outlook supplied no setting. An object with no lead time means Off.
    let minutesBeforeStart: UInt32?

    init(minutesBeforeStart: UInt32?) {
        self.minutesBeforeStart = minutesBeforeStart
    }

    init?(alarms: [EKAlarm]?) {
        guard let alarm = alarms?.first else {
            self.init(minutesBeforeStart: nil)
            return
        }
        guard alarms?.count == 1, alarm.absoluteDate == nil, alarm.proximity == .none,
              alarm.structuredLocation == nil, alarm.type == .display || alarm.type == .audio,
              let minutes = UInt32(exactly: -alarm.relativeOffset / 60) else { return nil }
        self.init(minutesBeforeStart: minutes)
    }

    func apply(to event: EKEvent) {
        guard event.isNew || Self(alarms: event.alarms) != self else { return }
        event.alarms = minutesBeforeStart.map { [EKAlarm(relativeOffset: -TimeInterval($0) * 60)] } ?? []
    }
}

struct OutlookSnapshot: Decodable {
    struct Event: Decodable {
        let uid: String
        let title: String
        let location: String?
        let start: String
        let end: String
        let allDay: Bool
        let free: Bool
        let reminder: OutlookReminder?
        let kind: String?
        let version: String?
        let link: String?
        let joinLink: String?
        let response: String?
        let meeting: Bool?

        var values: CalendarFields {
            CalendarFields(title: title, location: location, start: start, end: end, allDay: allDay,
                           free: free, reminder: reminder)
        }
    }

    let accountKey: String?
    let windowStart: String
    let windowEnd: String
    let fetchedAt: String
    let events: [Event]
    let plan: TwoWayPlan?
}

enum CalendarMirrorError: LocalizedError {
    case accessRequired
    case localSourceUnavailable
    case linkedCalendarUnavailable
    case invalidSnapshot
    case calendarCreation(NSError)
    case eventUpdate(NSError)

    var errorDescription: String? {
        switch self {
        case .accessRequired:
            return "Allow Calendar Bridge access in System Settings under Privacy & Security → Calendars, then try again."
        case .linkedCalendarUnavailable:
            return "The linked On My Mac calendar is unavailable. Open Apple Calendar and check that it is still present."
        case .localSourceUnavailable:
            return "In Apple Calendar, choose File → New Calendar → On My Mac, then enable calendar sync again."
        case .invalidSnapshot:
            return "Outlook’s latest calendar data could not be read. Refresh Outlook and try again."
        case .calendarCreation(let error):
            return "Apple Calendar could not create the local Outlook calendar (\(error.domain) \(error.code))."
        case .eventUpdate(let error):
            return "Apple Calendar could not save the Outlook events (\(error.domain) \(error.code))."
        }
    }
}

@MainActor
final class CalendarMirror {
    struct Binding: Codable {
        let calendarID: String
        var start: Date?
        var end: Date?
        var lastSync: Date?
        var count: Int?
    }

    let store = EKEventStore()
    // Names for the overlap list. They stay in memory and are never written to disk or sent.
    var personalTitles = [String: String]()
    private let bindingKey = "outlookLocalCalendar"

    var binding: Binding? {
        UserDefaults.standard.data(forKey: bindingKey)
            .flatMap { try? JSONDecoder().decode(Binding.self, from: $0) }
    }

    var hasAccess: Bool {
        EKEventStore.authorizationStatus(for: .event) == .fullAccess
    }

    var awaitingPermissionForLinkedCalendar: Bool {
        binding != nil && EKEventStore.authorizationStatus(for: .event) == .notDetermined
    }

    var summary: CalendarMirrorSummary? {
        guard hasAccess,
              let binding, let lastSync = binding.lastSync, let count = binding.count,
              let calendar = store.calendar(withIdentifier: binding.calendarID),
              calendar.source?.sourceType == .local, calendar.allowsContentModifications else {
            return nil
        }
        return CalendarMirrorSummary(lastSync: lastSync, count: count)
    }

    func requestAccess() async throws {
        if !hasAccess {
            guard try await store.requestFullAccessToEvents() else {
                throw CalendarMirrorError.accessRequired
            }
        }
        store.reset()
    }

    func latestSnapshot() throws -> OutlookSnapshot {
        let support = try FileManager.default.url(
            for: .applicationSupportDirectory, in: .userDomainMask, appropriateFor: nil, create: false
        )
        let file = support.appendingPathComponent("Outlook Calendar Bridge/state/events.json")
        do {
            return try JSONDecoder().decode(OutlookSnapshot.self, from: Data(contentsOf: file))
        } catch {
            throw CalendarMirrorError.invalidSnapshot
        }
    }

    func applySnapshot() throws -> CalendarMirrorSummary {
        guard hasAccess else { throw CalendarMirrorError.accessRequired }
        let snapshot = try latestSnapshot()
        let iso = ISO8601DateFormatter()
        guard let start = iso.date(from: snapshot.windowStart),
              let end = iso.date(from: snapshot.windowEnd), start < end,
              let fetched = iso.date(from: snapshot.fetchedAt) else {
            throw CalendarMirrorError.invalidSnapshot
        }
        let day = dateFormatter(format: "yyyyMMdd", zone: .current)
        let utc = dateFormatter(format: "yyyyMMdd'T'HHmmss'Z'", zone: TimeZone(secondsFromGMT: 0)!)
        let records = try snapshot.events.map { event in
            let formatter = event.allDay ? day : utc
            guard let eventStart = formatter.date(from: event.start),
                  let eventEnd = formatter.date(from: event.end),
                  MacEventURL.isUID(event.uid) else {
                throw CalendarMirrorError.invalidSnapshot
            }
            let finish = event.allDay && eventEnd <= eventStart
                ? Calendar.current.date(byAdding: .day, value: 1, to: eventStart) ?? eventStart
                : max(eventStart, eventEnd)
            return (event: event, start: eventStart, end: finish)
        }

        store.reset()
        let calendar = try linkedCalendar()
        var links = try eventLinks(in: calendar, account: snapshot.accountKey)
        var windows = [DateInterval(start: start, end: end)]
        if let previous = binding, let oldStart = previous.start, let oldEnd = previous.end, oldStart < oldEnd,
           oldStart != start || oldEnd != end {
            windows.append(DateInterval(start: oldStart, end: oldEnd))
        }

        var seenIDs = Set<String>()
        var copies: [String: EKEvent] = [:]
        var duplicates: [EKEvent] = []
        func collect(_ event: EKEvent) {
            let id = event.calendarItemIdentifier
            guard seenIDs.insert(id).inserted, let uid = links.uid(id: id, url: event.url) else { return }
            if copies[uid] == nil { copies[uid] = event }
            else { duplicates.append(event) }
        }
        for window in calendarQueryWindows(windows) {
            let predicate = store.predicateForEvents(
                withStart: window.start.addingTimeInterval(-172_800),
                end: window.end.addingTimeInterval(172_800),
                calendars: [calendar]
            )
            for event in store.events(matching: predicate) { collect(event) }
        }
        var retired = Set<String>()
        for id in links.entries.keys where !seenIDs.contains(id) {
            if let copy = store.calendarItem(withIdentifier: id) as? EKEvent,
               copy.calendar.calendarIdentifier == calendar.calendarIdentifier {
                collect(copy)
            } else {
                retired.insert(id)
            }
        }

        var changed = false
        var pairs: [(OutlookSnapshot.Event, EKEvent)] = []
        do {
            for record in records {
                let source = record.event
                let older = copies.removeValue(forKey: source.uid)
                let event = older ?? EKEvent(eventStore: store)
                pairs.append((source, event))
                let availability: EKEventAvailability? = source.free
                    ? (calendar.supportedEventAvailabilities.contains(.free) ? .free : nil)
                    : (calendar.supportedEventAvailabilities.contains(.busy) ? .busy : nil)

                if older == nil {
                    event.calendar = calendar
                    event.url = try MacEventURL.provisional(source.uid)
                } else if event.title == source.title && event.location == source.location
                            && event.startDate == record.start && event.endDate == record.end
                            && event.isAllDay == source.allDay
                            && (source.reminder == nil || OutlookReminder(alarms: event.alarms) == source.reminder)
                            && (availability == nil || event.availability == availability) {
                    continue
                }
                event.title = source.title
                event.location = source.location
                event.isAllDay = source.allDay
                event.timeZone = source.allDay ? nil : utc.timeZone
                event.startDate = record.start
                event.endDate = record.end
                if let availability { event.availability = availability }
                source.reminder?.apply(to: event)
                try store.save(event, span: .thisEvent, commit: false)
                changed = true
            }
            for event in Array(copies.values) + duplicates {
                retired.insert(event.calendarItemIdentifier)
                try store.remove(event, span: .thisEvent, commit: false)
                changed = true
            }
            if changed { try store.commit() }
            try links.publish(pairs, removing: retired, at: dataURL("mac-event-links.json"), store: store)
        } catch {
            store.reset()
            throw CalendarMirrorError.eventUpdate(error as NSError)
        }

        try saveBinding(Binding(
            calendarID: calendar.calendarIdentifier, start: start, end: end,
            lastSync: fetched, count: records.count
        ))
        return CalendarMirrorSummary(lastSync: fetched, count: records.count)
    }

    func managedCalendar() throws -> EKCalendar {
        if let binding, let calendar = store.calendar(withIdentifier: binding.calendarID),
           calendar.source?.sourceType == .local, calendar.allowsContentModifications {
            return calendar
        }
        let local = store.sources.first(where: { $0.sourceType == .local })
            ?? store.calendars(for: .event).first(where: { $0.source?.sourceType == .local })?.source
        guard let source = local else {
            throw CalendarMirrorError.localSourceUnavailable
        }
        let calendar = EKCalendar(for: .event, eventStore: store)
        calendar.title = "Outlook (On My Mac)"
        calendar.source = source
        do {
            try store.saveCalendar(calendar, commit: true)
        } catch {
            throw CalendarMirrorError.calendarCreation(error as NSError)
        }
        try saveBinding(Binding(calendarID: calendar.calendarIdentifier))
        return calendar
    }

    func saveBinding(_ value: Binding) throws {
        UserDefaults.standard.set(try JSONEncoder().encode(value), forKey: bindingKey)
    }

    // Disconnect is narrower than deleting a calendar. A user can put unrelated
    // events in the same calendar or move an appointment to a different one.
    func removeLinkedCopies(account: String) throws -> Int {
        guard let binding else { return 0 }
        guard hasAccess else { throw CalendarMirrorError.accessRequired }
        store.reset()
        guard let calendar = store.calendar(withIdentifier: binding.calendarID),
              calendar.source?.sourceType == .local, calendar.allowsContentModifications else {
            throw CalendarMirrorError.linkedCalendarUnavailable
        }
        let links = try eventLinks(in: calendar, account: account)
        let snapshot = try latestSnapshot()
        guard snapshot.accountKey == account else { throw CalendarMirrorError.invalidSnapshot }
        let expected = Dictionary(snapshot.events.map { ($0.uid, $0) }, uniquingKeysWith: { first, _ in first })
        let dates = CalendarDates(self)
        var preserved = 0
        var changed = false
        defer { store.reset() }
        for (id, entry) in links.entries {
            guard let item = store.calendarItem(withIdentifier: id) as? EKEvent,
                  item.calendar.calendarIdentifier == binding.calendarID else { continue }
            guard let original = expected[entry.uid], !item.hasAttendees, !item.hasRecurrenceRules,
                  !item.hasNotes, !item.isDetached, dates.values(item).matches(original.values),
                  links.ownsURL(id: id, uid: entry.uid, current: item.url) else {
                preserved += 1
                continue
            }
            try store.remove(item, span: .thisEvent, commit: false)
            changed = true
        }
        if changed { try store.commit() }
        return preserved
    }

    func forgetBinding() {
        UserDefaults.standard.removeObject(forKey: bindingKey)
        store.reset()
    }

    func dateFormatter(format: String, zone: TimeZone) -> DateFormatter {
        let formatter = DateFormatter()
        formatter.locale = Locale(identifier: "en_US_POSIX")
        formatter.calendar = Calendar(identifier: .gregorian)
        formatter.timeZone = zone
        formatter.dateFormat = format
        return formatter
    }
}
