import EventKit
import Foundation

struct CalendarFields: Codable, Equatable {
    let title: String
    let location: String?
    let start: String
    let end: String
    let allDay: Bool
    let free: Bool?
    let reminder: OutlookReminder?

    func matches(_ outlook: CalendarFields) -> Bool {
        title == outlook.title && location == outlook.location && start == outlook.start
            && end == outlook.end && allDay == outlook.allDay && (free == nil || free == outlook.free)
            && (outlook.reminder == nil || reminder == outlook.reminder)
    }
}

struct SyncDecision: Codable {
    let uid: String
    let choice: String
    let version: String
    var stamp: String?
}

struct SyncIssue: Decodable, Identifiable {
    let uid: String
    let title: String
    let reason: String
    let options: [String]
    let version: String
    let stamp: String
    let link: String?
    var id: String { uid }
}

struct TwoWayPlan: Decodable {
    struct Step: Decodable {
        let uid: String
        let localId: String?
    }
    let ticket: String
    let calendarID: String
    let apply: [Step]
    let remove: [Step]
    let forget: [String]
    let issues: [SyncIssue]
    let message: String?
}

struct LocalItem: Codable, Equatable {
    let marker: String?
    let values: CalendarFields
    let recurring: Bool
    let hasGuests: Bool

    private enum CodingKeys: String, CodingKey { case marker, recurring, hasGuests }

    init(event: EKEvent, fields: CalendarFields, links: MacEventLinks) {
        marker = links.uid(id: event.calendarItemIdentifier, url: event.url)
        values = fields
        recurring = event.hasRecurrenceRules || event.isDetached
        hasGuests = event.hasAttendees
    }

    init(from decoder: Decoder) throws {
        let c = try decoder.container(keyedBy: CodingKeys.self)
        marker = try c.decodeIfPresent(String.self, forKey: .marker)
        recurring = try c.decode(Bool.self, forKey: .recurring)
        hasGuests = try c.decode(Bool.self, forKey: .hasGuests)
        values = try CalendarFields(from: decoder)
    }

    func encode(to encoder: Encoder) throws {
        var c = encoder.container(keyedBy: CodingKeys.self)
        try c.encodeIfPresent(marker, forKey: .marker)
        try c.encode(recurring, forKey: .recurring)
        try c.encode(hasGuests, forKey: .hasGuests)
        try values.encode(to: encoder)
    }
}

struct CalendarCapture: Encodable {
    let calendarID: String
    let accountKey: String
    let ticket: String
    let windowStart: String
    let windowEnd: String
    let zone: String
    let items: [String: LocalItem]
    let elsewhere: Set<String>
    let decision: SyncDecision?
}

private struct SyncLedger: Codable {
    struct Entry: Codable {
        let localId: String
        let local: CalendarFields
        let outlook: CalendarFields
        let version: String?
    }
    let calendarID: String
    let accountKey: String
    var entries: [String: Entry]
}

struct CalendarSyncResult {
    let summary: CalendarMirrorSummary
    let issues: [SyncIssue]
    let meetings: [OutlookSnapshot.Event]
    let message: String?
}

struct CalendarDates {
    let day: DateFormatter
    let utc: DateFormatter

    @MainActor init(_ mirror: CalendarMirror) {
        day = mirror.dateFormatter(format: "yyyyMMdd", zone: .current)
        utc = mirror.dateFormatter(format: "yyyyMMdd'T'HHmmss'Z'", zone: TimeZone(secondsFromGMT: 0)!)
    }

    func values(_ event: EKEvent) -> CalendarFields {
        let format = event.isAllDay ? day : utc
        let canSetAvailability = event.calendar.supportedEventAvailabilities.contains(.free)
            && event.calendar.supportedEventAvailabilities.contains(.busy)
        return CalendarFields(title: event.title ?? "", location: event.location.flatMap { $0.isEmpty ? nil : $0 },
                              start: format.string(from: event.startDate), end: format.string(from: event.endDate),
                              allDay: event.isAllDay, free: canSetAvailability ? event.availability == .free : nil,
                              reminder: OutlookReminder(alarms: event.alarms))
    }

    func update(_ event: EKEvent, from row: OutlookSnapshot.Event) throws {
        try update(event, fields: row.values)
    }

    func update(_ event: EKEvent, fields: CalendarFields) throws {
        let format = fields.allDay ? day : utc
        guard let start = format.date(from: fields.start), let end = format.date(from: fields.end), end >= start else {
            throw CalendarMirrorError.invalidSnapshot
        }
        event.title = fields.title
        event.location = fields.location
        event.isAllDay = fields.allDay
        event.timeZone = fields.allDay ? nil : utc.timeZone
        event.startDate = start
        event.endDate = end
        if let free = fields.free, event.calendar.supportedEventAvailabilities.contains(free ? .free : .busy) {
            event.availability = free ? .free : .busy
        }
        fields.reminder?.apply(to: event)
    }
}

extension CalendarMirror {
    func dataURL(_ filename: String) throws -> URL {
        let folder = try FileManager.default.url(for: .applicationSupportDirectory, in: .userDomainMask,
                                                 appropriateFor: nil, create: false)
        return folder.appendingPathComponent("Outlook Calendar Bridge/state").appendingPathComponent(filename)
    }

    private func writePrivate<T: Encodable>(_ value: T, to name: String) throws {
        let url = try dataURL(name)
        try JSONEncoder().encode(value).write(to: url, options: .atomic)
        try FileManager.default.setAttributes([.posixPermissions: 0o600], ofItemAtPath: url.path)
    }

    private func ledger(_ calendar: EKCalendar, account: String) throws -> SyncLedger {
        let url = try dataURL("two-way-ledger.json")
        guard FileManager.default.fileExists(atPath: url.path) else {
            return SyncLedger(calendarID: calendar.calendarIdentifier, accountKey: account, entries: [:])
        }
        let data = try JSONDecoder().decode(SyncLedger.self, from: Data(contentsOf: url))
        guard data.calendarID == calendar.calendarIdentifier, data.accountKey == account else {
            throw CalendarMirrorError.linkedCalendarUnavailable
        }
        return data
    }

    func linkedCalendar() throws -> EKCalendar {
        guard hasAccess else { throw CalendarMirrorError.accessRequired }
        if let binding {
            guard let calendar = store.calendar(withIdentifier: binding.calendarID),
                  calendar.source?.sourceType == .local, calendar.allowsContentModifications else {
                throw CalendarMirrorError.linkedCalendarUnavailable
            }
            return calendar
        }
        if FileManager.default.fileExists(atPath: try dataURL("two-way-ledger.json").path) {
            throw CalendarMirrorError.linkedCalendarUnavailable
        }
        return try managedCalendar()
    }

    private func inventory(in calendar: EKCalendar, from start: Date, to end: Date,
                           tracking: Set<String>) -> ([String: EKEvent], Set<String>) {
        let predicate = store.predicateForEvents(withStart: start, end: end, calendars: [calendar])
        var events = [String: EKEvent]()
        let testID = ConnectionProbe.localReceipt?["id"]
        for event in store.events(matching: predicate) where !ConnectionProbe.isTestEvent(event, knownID: testID) {
            events[event.calendarItemIdentifier] = event
        }
        var elsewhere = Set<String>()
        for id in tracking where events[id] == nil {
            if let event = store.calendarItem(withIdentifier: id) as? EKEvent, !ConnectionProbe.isTestEvent(event, knownID: testID) {
                if event.calendar.calendarIdentifier == calendar.calendarIdentifier {
                    events[id] = event
                } else {
                    elsewhere.insert(id)
                }
            }
        }
        return (events, elsewhere)
    }

    func capture(account: String, decision: SyncDecision? = nil) throws -> CalendarCapture {
        store.reset()
        let calendar = try linkedCalendar()
        let base = try ledger(calendar, account: account)
        let dates = CalendarDates(self)
        let iso = ISO8601DateFormatter()
        let now = Date()
        let start = now.addingTimeInterval(-30 * 86400)
        let end = now.addingTimeInterval(365 * 86400)
        let (events, elsewhere) = inventory(in: calendar, from: start, to: end,
                                            tracking: Set(base.entries.values.map(\.localId)))
        let links = try eventLinks(in: calendar, account: account)
        let items = events.mapValues { LocalItem(event: $0, fields: dates.values($0), links: links) }
        let result = CalendarCapture(calendarID: calendar.calendarIdentifier, accountKey: account,
                                     ticket: UUID().uuidString, windowStart: iso.string(from: start),
                                     windowEnd: iso.string(from: end), zone: TimeZone.current.identifier,
                                     items: items, elsewhere: elsewhere, decision: decision)
        try writePrivate(result, to: "capture.json")
        return result
    }

    func finish(_ capture: CalendarCapture) throws -> CalendarSyncResult {
        let snapshot = try JSONDecoder().decode(OutlookSnapshot.self, from: Data(contentsOf: dataURL("two-way-result.json")))
        let iso = ISO8601DateFormatter()
        guard let plan = snapshot.plan, plan.ticket == capture.ticket, plan.calendarID == capture.calendarID,
              let start = iso.date(from: snapshot.windowStart), let end = iso.date(from: snapshot.windowEnd),
              let fetched = iso.date(from: snapshot.fetchedAt) else { throw CalendarMirrorError.invalidSnapshot }
        store.reset()
        let calendar = try linkedCalendar()
        guard calendar.calendarIdentifier == capture.calendarID else { throw CalendarMirrorError.linkedCalendarUnavailable }
        var base = try ledger(calendar, account: capture.accountKey)
        let dates = CalendarDates(self)
        let (live, elsewhere) = inventory(in: calendar, from: start, to: end, tracking: Set(capture.items.keys))
        var links = try eventLinks(in: calendar, account: capture.accountKey)
        let current = live.mapValues { LocalItem(event: $0, fields: dates.values($0), links: links) }
        let markers = Set(current.values.compactMap(\.marker))
        let rows = Dictionary(snapshot.events.map { ($0.uid, $0) }, uniquingKeysWith: { _, last in last })
        var applied = [(OutlookSnapshot.Event, EKEvent)]()
        var retired = Set<String>()
        var changed = false
        var deferred = false
        do {
            for uid in plan.forget {
                if let entry = base.entries.removeValue(forKey: uid) { retired.insert(entry.localId) }
            }
            for step in plan.apply {
                guard let row = rows[step.uid] else { throw CalendarMirrorError.invalidSnapshot }
                let event: EKEvent
                if let id = step.localId {
                    guard let prior = capture.items[id] else { throw CalendarMirrorError.invalidSnapshot }
                    guard current[id] == prior, let copy = live[id] else {
                        // A new post may already be in Outlook when the user moves or edits its Mac copy.
                        if base.entries[step.uid] == nil && !elsewhere.contains(id) {
                            base.entries[step.uid] = .init(localId: id, local: prior.values, outlook: row.values, version: row.version)
                        }
                        deferred = true
                        continue
                    }
                    event = copy
                } else {
                    if markers.contains(row.uid) { deferred = true; continue }
                    event = EKEvent(eventStore: store)
                    event.calendar = calendar
                    event.url = try MacEventURL.provisional(row.uid)
                }
                let before = step.localId.flatMap { current[$0]?.values }
                if before?.matches(row.values) != true {
                    try dates.update(event, from: row)
                    try store.save(event, span: .thisEvent, commit: false)
                    changed = true
                }
                applied.append((row, event))
            }
            for step in plan.remove {
                guard let id = step.localId, let prior = capture.items[id] else { throw CalendarMirrorError.invalidSnapshot }
                if let event = live[id] {
                    guard current[id] == prior else { deferred = true; continue }
                    try store.remove(event, span: .thisEvent, commit: false)
                    changed = true
                }
                base.entries.removeValue(forKey: step.uid)
                retired.insert(id)
            }
            if changed { try store.commit() }
            try links.publish(applied, removing: retired, at: dataURL("mac-event-links.json"), store: store)
        } catch {
            store.reset()
            throw CalendarMirrorError.eventUpdate(error as NSError)
        }
        for (row, event) in applied {
            base.entries[row.uid] = .init(localId: event.calendarItemIdentifier, local: dates.values(event),
                                           outlook: row.values, version: row.version)
        }
        try writePrivate(base, to: "two-way-ledger.json")
        try saveBinding(Binding(calendarID: calendar.calendarIdentifier, start: start, end: end,
                                lastSync: fetched, count: rows.count))
        return CalendarSyncResult(summary: .init(lastSync: fetched, count: rows.count), issues: plan.issues,
                                  meetings: snapshot.events.filter { $0.meeting == true }.sorted { $0.start < $1.start },
                                  message: plan.message ?? (deferred ? "Recent Mac edits will sync on the next refresh." : nil))
    }
}
