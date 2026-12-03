import EventKit
import Foundation

struct CalendarMirrorSummary {
    let lastSync: Date
    let count: Int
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
        let kind: String?
        let version: String?
        let link: String?
        let response: String?
        let meeting: Bool?

        var values: CalendarFields {
            CalendarFields(title: title, location: location, start: start, end: end, allDay: allDay, free: free)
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
            return "Allow Outlook Calendar Bridge access in System Settings under Privacy & Security → Calendars, then try again."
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
                  event.uid.count == 64, event.uid.allSatisfy({ "0123456789abcdef".contains($0) }),
                  let marker = URL(string: "x-outlook-calendar-bridge://event/\(event.uid)") else {
                throw CalendarMirrorError.invalidSnapshot
            }
            let finish = event.allDay && eventEnd <= eventStart
                ? Calendar.current.date(byAdding: .day, value: 1, to: eventStart) ?? eventStart
                : max(eventStart, eventEnd)
            return (event: event, start: eventStart, end: finish, marker: marker)
        }

        let calendar = try managedCalendar()
        var windows = [(start, end)]
        if let previous = binding, let oldStart = previous.start, let oldEnd = previous.end,
           oldStart != start || oldEnd != end {
            windows.append((oldStart, oldEnd))
        }

        var seenIDs = Set<String>()
        var copies: [String: EKEvent] = [:]
        var duplicates: [EKEvent] = []
        for (from, to) in windows {
            let predicate = store.predicateForEvents(
                withStart: from.addingTimeInterval(-172_800),
                end: to.addingTimeInterval(172_800),
                calendars: [calendar]
            )
            for event in store.events(matching: predicate) {
                guard let marker = event.url, marker.scheme == "x-outlook-calendar-bridge",
                      marker.host == "event", seenIDs.insert(event.calendarItemIdentifier).inserted else {
                    continue
                }
                let uid = String(marker.path.dropFirst())
                if copies[uid] == nil {
                    copies[uid] = event
                } else {
                    duplicates.append(event)
                }
            }
        }

        var changed = false
        do {
            for record in records {
                let source = record.event
                let older = copies.removeValue(forKey: source.uid)
                let event = older ?? EKEvent(eventStore: store)
                let availability: EKEventAvailability? = source.free
                    ? (calendar.supportedEventAvailabilities.contains(.free) ? .free : nil)
                    : (calendar.supportedEventAvailabilities.contains(.busy) ? .busy : nil)

                if older == nil {
                    event.calendar = calendar
                    event.url = record.marker
                } else if event.title == source.title && event.location == source.location
                            && event.startDate == record.start && event.endDate == record.end
                            && event.isAllDay == source.allDay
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
                try store.save(event, span: .thisEvent, commit: false)
                changed = true
            }
            for event in Array(copies.values) + duplicates {
                try store.remove(event, span: .thisEvent, commit: false)
                changed = true
            }
            if changed { try store.commit() }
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

    func dateFormatter(format: String, zone: TimeZone) -> DateFormatter {
        let formatter = DateFormatter()
        formatter.locale = Locale(identifier: "en_US_POSIX")
        formatter.calendar = Calendar(identifier: .gregorian)
        formatter.timeZone = zone
        formatter.dateFormat = format
        return formatter
    }
}
