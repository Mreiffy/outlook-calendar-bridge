import EventKit
import Foundation

enum ConnectionStep: String, CaseIterable, Identifiable {
    case microsoft = "Microsoft sign-in and calendar read"
    case calendar = "Apple Calendar permission"
    case incoming = "Outlook to Apple Calendar"
    case outgoing = "Apple Calendar to Outlook"
    case cleanup = "Remove the test appointment"
    var id: Self { self }
}

struct CheckResult {
    enum State: String {
        case waiting, running, passed, action, skipped

        var description: String {
            switch self {
            case .waiting: return "Waiting"
            case .running: return "In progress"
            case .passed: return "Passed"
            case .action: return "Action needed"
            case .skipped: return "Skipped"
            }
        }
    }
    let state: State
    let message: String
    init(_ state: State, _ message: String) { self.state = state; self.message = message }
}

struct ConnectionCheckError: LocalizedError {
    let message: String
    init(_ message: String) { self.message = message }
    var errorDescription: String? { message }
}

struct ConnectionProbe: Decodable {
    let token: String
    let calendarID: String
    let start: String
    let localID: String?

    static var localReceipt: [String: String]? {
        UserDefaults.standard.dictionary(forKey: "outlookConnectionTestEvent") as? [String: String]
    }

    static func isTestEvent(_ event: EKEvent, knownID: String?) -> Bool {
        event.calendarItemIdentifier == knownID ||
            (event.url?.scheme == "x-outlook-calendar-bridge" && event.url?.host == "connection-test")
    }

    var marker: URL? {
        guard UUID(uuidString: token) != nil else { return nil }
        return URL(string: "x-outlook-calendar-bridge://connection-test/" + token)
    }

    func arguments(_ action: String) -> [String] {
        ["connection-test", action, "--token", token, "--calendar", calendarID]
    }
}

struct ProbeReply: Decodable {
    let probe: ConnectionProbe
    let event: OutlookSnapshot.Event
}

extension CalendarMirror {
    func verifyReadOnlyCopy() throws -> Int {
        let snapshot = try latestSnapshot()
        let iso = ISO8601DateFormatter()
        guard let from = iso.date(from: snapshot.windowStart), let to = iso.date(from: snapshot.windowEnd) else {
            throw CalendarMirrorError.invalidSnapshot
        }
        store.reset()
        let calendar = try linkedCalendar()
        let links = try eventLinks(in: calendar, account: snapshot.accountKey)
        let filter = store.predicateForEvents(withStart: from.addingTimeInterval(-172800),
                                              end: to.addingTimeInterval(172800), calendars: [calendar])
        var copies = [String: EKEvent]()
        for event in store.events(matching: filter) {
            guard let key = links.uid(id: event.calendarItemIdentifier, url: event.url) else { continue }
            guard copies.updateValue(event, forKey: key) == nil else {
                throw ConnectionCheckError("Apple Calendar has duplicate copies. Choose Sync Now and test again.")
            }
        }
        let dates = CalendarDates(self)
        let matches = snapshot.events.filter { row in
            copies[row.uid].map { dates.values($0).matches(row.values) } == true
        }.count
        guard matches == snapshot.events.count, copies.count == matches else {
            throw ConnectionCheckError("Only \(matches) of \(snapshot.events.count) Outlook events matched the local copy. Choose Sync Now and test again.")
        }
        return matches
    }

    private func probeCalendar(_ probe: ConnectionProbe) throws -> EKCalendar {
        guard hasAccess else { throw CalendarMirrorError.accessRequired }
        guard let calendar = store.calendar(withIdentifier: probe.calendarID),
              calendar.source?.sourceType == .local, calendar.allowsContentModifications else {
            throw CalendarMirrorError.linkedCalendarUnavailable
        }
        return calendar
    }

    private func localProbe(_ probe: ConnectionProbe) throws -> EKEvent? {
        store.reset()
        let calendar = try probeCalendar(probe)
        guard let marker = probe.marker, let start = ISO8601DateFormatter().date(from: probe.start) else {
            throw CalendarMirrorError.invalidSnapshot
        }
        let predicate = store.predicateForEvents(withStart: start.addingTimeInterval(-86400),
                                                end: start.addingTimeInterval(86400), calendars: [calendar])
        var candidates = store.events(matching: predicate).filter { $0.url == marker }
        let receipt = ConnectionProbe.localReceipt
        let id = probe.localID ?? (receipt?["token"] == probe.token ? receipt?["id"] : nil)
        if let id, let known = store.calendarItem(withIdentifier: id) as? EKEvent,
           !candidates.contains(where: { $0.calendarItemIdentifier == id }) {
            candidates.append(known)
        }
        guard candidates.count <= 1, candidates.allSatisfy({
            $0.calendar.calendarIdentifier == probe.calendarID && $0.url == marker &&
            !$0.hasAttendees && !$0.hasRecurrenceRules && !$0.isDetached
        }) else {
            throw ConnectionCheckError("The test appointment moved, changed, or gained guests. Check it in Apple Calendar.")
        }
        return candidates.first
    }

    func applyProbe(_ reply: ProbeReply, creating: Bool) throws -> EKEvent {
        let probe = reply.probe
        let previous = try localProbe(probe)
        guard creating || previous != nil else { throw ConnectionCheckError("Apple Calendar lost the test appointment.") }
        let event = previous ?? EKEvent(eventStore: store)
        if previous == nil {
            event.calendar = try probeCalendar(probe)
            event.url = probe.marker
            event.alarms = []
        }
        let dates = CalendarDates(self)
        try dates.update(event, from: reply.event)
        try store.save(event, span: .thisEvent)
        UserDefaults.standard.set(["token": probe.token, "id": event.calendarItemIdentifier], forKey: "outlookConnectionTestEvent")
        guard let saved = try localProbe(probe), dates.values(saved).matches(reply.event.values) else {
            throw ConnectionCheckError("Apple Calendar did not confirm the change read from Outlook.")
        }
        return saved
    }

    func editProbe(_ probe: ConnectionProbe) throws -> (id: String, location: String) {
        guard let event = try localProbe(probe) else { throw ConnectionCheckError("The local test appointment is missing.") }
        event.location = "Checked in Apple Calendar"
        try store.save(event, span: .thisEvent)
        guard let saved = try localProbe(probe), let location = saved.location, location == "Checked in Apple Calendar" else {
            throw ConnectionCheckError("Apple Calendar did not save the test edit.")
        }
        return (saved.calendarItemIdentifier, location)
    }

    func removeProbe(_ probe: ConnectionProbe) throws {
        if let event = try localProbe(probe) {
            try store.remove(event, span: .thisEvent)
            guard try localProbe(probe) == nil else { throw ConnectionCheckError("Apple Calendar cleanup is pending.") }
        }
        if ConnectionProbe.localReceipt?["token"] == probe.token {
            UserDefaults.standard.removeObject(forKey: "outlookConnectionTestEvent")
        }
    }
}
