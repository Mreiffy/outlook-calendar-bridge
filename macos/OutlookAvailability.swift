import CryptoKit
import EventKit
import Foundation

enum BusyMode: String, Codable, CaseIterable {
    case off, all, selected
    var label: String {
        switch self {
        case .off: return "Off"
        case .all: return "All calendars"
        case .selected: return "Choose calendars"
        }
    }
}

struct ProtectedHours: Codable, Equatable {
    // Monday is 1 and Sunday is 7. Times are minutes after midnight on this Mac's clock.
    var days = [1, 2, 3, 4, 5]
    var start = 9 * 60
    var end = 18 * 60

    static let starts = Array(stride(from: 0, to: 1440, by: 30))
    static let ends = Array(stride(from: 30, through: 1440, by: 30))

    var valid: Bool { !days.isEmpty && start != end }
    var overnight: Bool { end < start }
    var argument: String { days.sorted().map(String.init).joined(separator: ",") + "@\(start)-\(end)" }

    mutating func set(_ day: Int, _ included: Bool) {
        days = Set(days).subtracting([day]).union(included ? [day] : []).sorted()
    }

    /// The seven days in the order this Mac shows them. Calendar counts Sunday as 1.
    static func ordered(firstWeekday: Int) -> [Int] {
        (0..<7).map { (firstWeekday + 5 + $0) % 7 + 1 }
    }
}

struct BusySelection: Codable, Equatable {
    var mode: BusyMode = .off
    var calendars: [String] = []
    var includeAllDay = false
    var includeFree = false
    var hours: ProtectedHours?
    var before = 0
    var after = 0

    static let travel = [0, 5, 10, 15, 20, 30, 45, 60, 90, 120]

    func includes(_ event: EKEvent) -> Bool {
        guard mode != .off, event.status != .canceled,
              event.url?.scheme != "x-outlook-calendar-bridge" else { return false }
        let me = event.attendees?.first(where: { $0.isCurrentUser })
        return includes(allDay: event.isAllDay, availability: event.availability, response: me?.participantStatus)
    }

    func includes(allDay: Bool, availability: EKEventAvailability, response: EKParticipantStatus?) -> Bool {
        if response == .declined { return false }
        // Apple often marks all-day entries Free, so they follow their own switch.
        if allDay { return includeAllDay }
        // Some calendars cannot record Free. Their events count as occupied.
        return includeFree || availability != .free
    }

    func saveArguments(owner: String) -> [String] {
        var args = ["set-busy-sources", "--owner", owner, "--mode", mode.rawValue]
        if mode != .off {
            if includeAllDay { args.append("--include-all-day") }
            if includeFree { args.append("--include-free") }
            if let hours { args += ["--hours", hours.argument] }
            if before > 0 { args += ["--before", String(before)] }
            if after > 0 { args += ["--after", String(after)] }
        }
        for id in calendars.sorted() { args += ["--calendar", id] }
        return args
    }
}

struct BusyCalendarChoice: Identifiable {
    let id: String
    let title: String
    let source: String
}

struct BusyStatus: Decodable {
    let blocks: Int
    let confirmed: Int
    let pending: Int
    let protected: Int
    let failed: Bool?
    let slowed: Bool?
    let refreshed: Bool?
    let earlier: Int?
    let overlaps: [BusyOverlap]?

    /// Outlook answered and accepted everything it was sent. A long first sync can still be in progress.
    var accepted: Bool { failed != true && slowed != true }
    var needsAttention: Bool { protected > 0 || failed == true }
    var complete: Bool { !needsAttention && pending == 0 && confirmed == blocks }

    var summary: String {
        if needsAttention { return "Needs attention" }
        if confirmed < blocks { return "\(confirmed) of \(blocks) verified" }
        if pending > 0 { return "\(pending) pending" }
        return "\(confirmed) verified"
    }

    var message: String {
        if protected > 0 { return "Review \(protected) changed Busy \(protected == 1 ? "appointment" : "appointments") in Outlook. The bridge left your edits in place." }
        if failed == true { return "Outlook could not save every Busy block. Sync Now will retry." }
        if slowed == true { return "Microsoft asked the bridge to slow down. Sync continues automatically." }
        if confirmed < blocks { return "Outlook confirmed \(confirmed) of \(blocks) private Busy blocks. Sync continues automatically." }
        if pending > 0 { return "The bridge is syncing \(pending) remaining \(pending == 1 ? "change" : "changes") to Outlook." }
        if blocks == 0 { return "Your Outlook availability is up to date." }
        return "Outlook confirmed \(confirmed) private Busy \(confirmed == 1 ? "block" : "blocks")."
    }
}

struct BusyPreview: Decodable, Equatable {
    struct Span: Decodable, Hashable {
        let start: Int
        let end: Int
    }
    let blocks: Int
    let add: Int
    let remove: Int
    let next: [Span]

    var summary: String {
        if blocks == 0 {
            return remove == 0 ? "No Busy blocks needed. Outlook already shows this time, or nothing matches."
                : "No Busy blocks needed. Saving removes \(remove)."
        }
        let total = "\(blocks) private Busy \(blocks == 1 ? "block" : "blocks") over the next year"
        if add == 0 && remove == 0 { return total + ". Nothing changes in Outlook." }
        return total + ". Saving adds \(add) and removes \(remove)."
    }
}

private struct AvailabilityEvent: Encodable {
    let start: Int
    let end: Int
    let allDay: Bool
    let uid: String?
    let name: String?
    let calendar: String
    let localKey: String?
    let neutral: Bool
    let workSource: Bool
}

private struct AvailabilityCapture: Encodable {
    let accountKey: String
    let selection: BusySelection
    let capturedAt: Int
    let start: Int
    let end: Int
    let zone: String
    let calendars: [String]
    let events: [AvailabilityEvent]
}

@MainActor
extension CalendarMirror {
    private func availabilityCalendars() throws -> [EKCalendar] {
        guard hasAccess else { throw CalendarMirrorError.accessRequired }
        let phone = try phoneState()
        let ids = Set([binding?.calendarID, phone?.calendarID, phone?.pairing?.calendarID].compactMap { $0 } +
                      (phone?.previous ?? []).map(\.calendarID))
        return store.calendars(for: .event).filter { !ids.contains($0.calendarIdentifier) }
    }

    func availabilityChoices() throws -> [BusyCalendarChoice] {
        try availabilityCalendars().map {
            BusyCalendarChoice(id: $0.calendarIdentifier, title: $0.title, source: $0.source?.title ?? "")
        }.sorted { ($0.source, $0.title, $0.id) < ($1.source, $1.title, $1.id) }
    }

    func captureAvailability(account: String, selection: BusySelection, ticket: UUID) throws -> URL {
        let now = Date()
        let today = Calendar.current.startOfDay(for: now)
        guard let until = Calendar.current.date(byAdding: .day, value: 365, to: today), !account.isEmpty else {
            throw CalendarMirrorError.invalidSnapshot
        }
        func fingerprint(_ value: String?) -> String? {
            guard let value, !value.isEmpty else { return nil }
            let text = value.trimmingCharacters(in: .whitespacesAndNewlines).lowercased().precomposedStringWithCanonicalMapping
            return SHA256.hash(data: Data((account + "\n" + text).utf8)).map { String(format: "%02x", $0) }.joined()
        }
        var events: [AvailabilityEvent] = []
        var calendars: [String] = []
        if selection.mode != .off {
            store.reset()
            let available = try availabilityCalendars()
            let chosen = selection.mode == .all ? available : available.filter { selection.calendars.contains($0.calendarIdentifier) }
            guard !chosen.isEmpty, selection.mode == .all || Set(chosen.map(\.calendarIdentifier)) == Set(selection.calendars) else {
                throw ConnectionCheckError("An Apple calendar is unavailable. Reconnect it or choose your calendars again in Outlook Availability.")
            }
            calendars = chosen.compactMap { fingerprint($0.calendarIdentifier) }.sorted()
            // An event can end shortly before midnight and leave its trip home in today's window.
            let after = TimeInterval(selection.after * 60)
            let predicate = store.predicateForEvents(withStart: today.addingTimeInterval(-after), end: until, calendars: chosen)
            var titles = [String: String]()
            for event in store.events(matching: predicate) {
                guard selection.includes(event),
                      let start = event.startDate, let end = event.endDate, end.addingTimeInterval(after) > now, end > start,
                      let calendar = event.calendar else { continue }
                let name = (event.title ?? "").trimmingCharacters(in: .whitespacesAndNewlines).lowercased()
                let key = fingerprint(calendar.calendarIdentifier + "/" + event.calendarItemIdentifier)
                if let key { titles[key] = event.title }
                events.append(AvailabilityEvent(start: Int(start.timeIntervalSince1970), end: Int(end.timeIntervalSince1970),
                    allDay: event.isAllDay,
                    uid: fingerprint(event.calendarItemExternalIdentifier), name: fingerprint(name),
                    calendar: calendar.calendarIdentifier,
                    localKey: key,
                    neutral: ["busy", "private event", "private appointment", "private"].contains(name),
                    workSource: calendar.source?.sourceType == .exchange || calendar.isSubscribed))
            }
            personalTitles = titles
        }
        let capture = AvailabilityCapture(accountKey: account, selection: selection, capturedAt: Int(now.timeIntervalSince1970),
            start: Int(today.timeIntervalSince1970), end: Int(until.timeIntervalSince1970),
            zone: TimeZone.current.identifier, calendars: calendars, events: events)
        let path = try dataURL("busy-capture-" + ticket.uuidString.lowercased() + ".json")
        try JSONEncoder().encode(capture).write(to: path, options: .atomic)
        try FileManager.default.setAttributes([.posixPermissions: 0o600], ofItemAtPath: path.path)
        return path
    }
}
