import EventKit
import Foundation

enum PhoneAction: Equatable { case check, retryTest, confirmMacView(calendarID: String), removePrevious }

struct PreviousPhoneDestination: Codable {
    let calendarID: String
    let sourceID: String
    let window: DateInterval?
    let pendingWindow: DateInterval?
    let items: [String: String]
    let pendingTest: PhonePairing?

    init?(_ state: PhoneCalendarState) {
        guard let calendarID = state.calendarID, let sourceID = state.sourceID else { return nil }
        self.calendarID = calendarID
        self.sourceID = sourceID
        self.window = state.window
        self.pendingWindow = state.pendingWindow
        self.items = state.items
        self.pendingTest = state.pairing.flatMap { test in
            test.calendarID == calendarID && test.sourceID == sourceID ? test : nil
        }
    }
}

extension PhoneCalendarState {
    // Builds 9 and 10 could retain a locally accepted calendar after iCloud rejected its creation.
    mutating func archiveUnconfirmedCalendar() -> Bool {
        guard awaitingDevice, let old = PreviousPhoneDestination(self) else { return false }
        if let test = old.pendingTest {
            guard test.confirmed == nil else { return false }
            pairing = nil
        }
        previous = (previous ?? []) + [old]
        calendarID = nil
        macViewCalendarID = nil
        displayTitle = nil
        items = [:]
        window = nil
        pendingWindow = nil
        lastVerified = nil
        needsUpdate = true
        // Keep sourceID pinned so a similarly named calendar on another account cannot take over.
        return true
    }
}

struct PhonePairing: Codable {
    let calendarID: String
    let sourceID: String
    let token: UUID
    let start: Date
    var submitted = false
    var localID: String?
    var confirmed: Date?

    init(calendarID: String, sourceID: String, now: Date = Date()) {
        self.calendarID = calendarID
        self.sourceID = sourceID
        self.token = UUID()
        self.start = Calendar.current.date(bySettingHour: 12, minute: 0, second: 0, of: now) ?? now
    }

    var title: String { "Syncalo check " + token.uuidString.prefix(6) }
    // A check sent before the app was renamed can still be waiting on the phone.
    func isOurs(_ title: String?) -> Bool { title == self.title || title == "Bridge check " + token.uuidString.prefix(6) }
    var marker: URL { URL(string: "x-outlook-calendar-bridge://phone-check/" + token.uuidString)! }
    var end: Date { start.addingTimeInterval(300) }

    func isReply(_ title: String?) -> Bool {
        title?.trimmingCharacters(in: .whitespacesAndNewlines).caseInsensitiveCompare("Ready") == .orderedSame
    }

    enum NextStep { case wait, sendTest, acknowledge, finish }

    func nextStep(observedTitle: String?, retry: Bool) -> NextStep {
        if confirmed != nil { return .finish }
        if let observedTitle { return isReply(observedTitle) ? .acknowledge : .wait }
        return (!submitted || retry) ? .sendTest : .wait
    }
}

@MainActor
extension CalendarMirror {
    // EventKit can commit to its Mac cache before iCloud accepts a calendar or event.
    // A new dedicated calendar must arrive from the phone and the test must come back with the user's edit.
    func advancePhoneSetup(_ state: inout PhoneCalendarState, action: PhoneAction) throws {
        store.reset()
        if state.pairing == nil {
            let sources = store.sources.filter { iCloudSource($0) && ($0.sourceIdentifier == state.sourceID || state.sourceID == nil) }
            guard sources.count == 1, let source = sources.first else {
                throw phoneProblem("Turn on iCloud Calendar for the same Apple Account on this Mac and your iPhone.")
            }
            let candidates = store.calendars(for: .event).filter {
                state.setupNames.contains($0.title) && $0.source?.sourceIdentifier == source.sourceIdentifier
            }
            guard !candidates.isEmpty else { return }
            guard candidates.count == 1, let candidate = candidates.first, candidate.allowsContentModifications,
                  !candidate.isSubscribed,
                  !(state.previous ?? []).contains(where: { $0.calendarID == candidate.calendarIdentifier }) else {
                throw phoneProblem("Create one new private, writable iCloud calendar with the setup name shown here.")
            }
            let now = Date()
            let filter = store.predicateForEvents(withStart: now.addingTimeInterval(-2 * 365 * 86400),
                                                   end: now.addingTimeInterval(2 * 365 * 86400), calendars: [candidate])
            guard store.events(matching: filter).isEmpty else {
                throw phoneProblem("That calendar already contains events. Choose a new empty private iCloud calendar for setup.")
            }
            state.pairing = PhonePairing(calendarID: candidate.calendarIdentifier, sourceID: source.sourceIdentifier)
            try savePhoneState(state)
        }
        guard var check = state.pairing else { return }
        guard state.sourceID == nil || state.sourceID == check.sourceID,
              !(state.previous ?? []).contains(where: { $0.calendarID == check.calendarID }) else {
            throw phoneProblem("The iPhone test belongs to a previous calendar. Check your iPhone calendar settings.")
        }
        let calendar = try phoneDestination(id: check.calendarID, sourceID: check.sourceID)
        let existing = try phoneCheckEvent(check, in: calendar)
        switch check.nextStep(observedTitle: existing.map { $0.title ?? "" }, retry: action == .retryTest) {
        case .wait: return
        case .sendTest:
            // A server rejection can remove a locally accepted test. Persist the attempt to avoid a retry loop.
            check.submitted = true
            state.pairing = check
            try savePhoneState(state)
            let event = EKEvent(eventStore: store)
            event.calendar = calendar
            event.title = check.title
            event.startDate = check.start
            event.endDate = check.end
            event.url = check.marker
            event.alarms = []
            if calendar.supportedEventAvailabilities.contains(.free) { event.availability = .free }
            try store.save(event, span: .thisEvent, commit: true)
            check.localID = event.calendarItemIdentifier
            state.pairing = check
            try savePhoneState(state)
            return
        case .acknowledge:
            // Persist the acknowledgement before removing the disposable test.
            check.confirmed = Date()
            state.pairing = check
            try savePhoneState(state)
        case .finish: break
        }

        try removePhoneCheck(check)
        state.calendarID = check.calendarID
        state.sourceID = check.sourceID
        state.displayTitle = calendar.title
        state.deviceConfirmedAt = check.confirmed
        state.macViewCalendarID = nil
        state.lastVerified = nil
        state.needsUpdate = true
        state.pairing = nil
        try savePhoneState(state)
    }

    func phoneCheckEvent(_ check: PhonePairing, in calendar: EKCalendar) throws -> EKEvent? {
        let filter = store.predicateForEvents(withStart: check.start.addingTimeInterval(-86400),
                                               end: check.end.addingTimeInterval(86400), calendars: [calendar])
        var matches = store.events(matching: filter).filter { $0.url == check.marker }
        if let id = check.localID, let recorded = store.calendarItem(withIdentifier: id) as? EKEvent,
           !matches.contains(where: { $0.calendarItemIdentifier == id }) { matches.append(recorded) }
        guard matches.count <= 1, matches.allSatisfy({
            $0.calendar.calendarIdentifier == check.calendarID && $0.url == check.marker &&
            $0.startDate == check.start && $0.endDate == check.end &&
            !$0.hasAttendees && !$0.hasRecurrenceRules && !$0.isDetached
        }) else { throw phoneProblem("The iPhone test appointment moved, changed time, or gained guests. Review it in Apple Calendar.") }
        return matches.first
    }

    func removePhoneCheck(_ check: PhonePairing) throws {
        let calendar = try phoneDestination(id: check.calendarID, sourceID: check.sourceID)
        if let event = try phoneCheckEvent(check, in: calendar) {
            guard check.isOurs(event.title) || check.isReply(event.title) else {
                throw phoneProblem("The iPhone test appointment was renamed. Review it in Apple Calendar before removing it.")
            }
            try store.remove(event, span: .thisEvent, commit: true)
        }
    }
}
