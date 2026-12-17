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

struct BusySelection: Codable, Equatable {
    var mode: BusyMode = .off
    var calendars: [String] = []
    var includeAllDay = false

    func includes(_ event: EKEvent) -> Bool {
        mode != .off && (includeAllDay || !event.isAllDay) &&
            event.status != .canceled && event.url?.scheme != "x-outlook-calendar-bridge"
    }

    func saveArguments(owner: String) -> [String] {
        var args = ["set-busy-sources", "--owner", owner, "--mode", mode.rawValue]
        if includeAllDay && mode != .off { args.append("--include-all-day") }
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
    let refreshed: Bool?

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
        if confirmed < blocks { return "Outlook confirmed \(confirmed) of \(blocks) private Busy blocks. Sync continues automatically." }
        if pending > 0 { return "The bridge is syncing \(pending) remaining \(pending == 1 ? "change" : "changes") to Outlook." }
        if blocks == 0 { return "Your Outlook availability is up to date." }
        return "Outlook confirmed \(confirmed) private Busy \(confirmed == 1 ? "block" : "blocks")."
    }
}

private struct AvailabilityEvent: Encodable {
    let start: Int
    let end: Int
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
            let predicate = store.predicateForEvents(withStart: today, end: until, calendars: chosen)
            for event in store.events(matching: predicate) {
                guard selection.includes(event),
                      let start = event.startDate, let end = event.endDate, end > now, end > start,
                      let calendar = event.calendar else { continue }
                let name = (event.title ?? "").trimmingCharacters(in: .whitespacesAndNewlines).lowercased()
                events.append(AvailabilityEvent(start: Int(start.timeIntervalSince1970), end: Int(end.timeIntervalSince1970),
                    uid: fingerprint(event.calendarItemExternalIdentifier), name: fingerprint(name),
                    calendar: calendar.calendarIdentifier,
                    localKey: fingerprint(calendar.calendarIdentifier + "/" + event.calendarItemIdentifier),
                    neutral: ["busy", "private event", "private appointment", "private"].contains(name),
                    workSource: calendar.source?.sourceType == .exchange || calendar.isSubscribed))
            }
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
