import CryptoKit
import Darwin
import EventKit
import Foundation

enum PhoneMode: String, Codable, CaseIterable, Identifiable {
    case off, busy, details

    var id: Self { self }
    var label: String {
        switch self {
        case .off: return "Off"
        case .busy: return "Busy times only"
        case .details: return "Event details"
        }
    }

    func fields(for event: OutlookSnapshot.Event) -> CalendarFields? {
        switch self {
        case .off: return nil
        case .busy:
            guard !event.free else { return nil }
            return CalendarFields(title: "Busy", location: nil, start: event.start, end: event.end,
                                  allDay: event.allDay, free: false, reminder: event.reminder)
        case .details: return event.values
        }
    }
}

struct PhoneCalendarState: Codable {
    static let title = "Outlook (iPhone)"
    let account: String
    let namespace: UUID
    var mode: PhoneMode
    var sourceID: String?
    var calendarID: String?
    var window: DateInterval?
    var pendingWindow: DateInterval?
    var items: [String: String] = [:]
    var lastVerified: Date?
    var needsUpdate = true
    var deviceConfirmedAt: Date?
    var macViewCalendarID: String?
    var displayTitle: String?
    var pairing: PhonePairing?
    var previous: [PreviousPhoneDestination]?

    var setupName: String { "Outlook Bridge " + namespace.uuidString.prefix(6) }
    var awaitingDevice: Bool { mode != .off && deviceConfirmedAt == nil }
    var awaitingMacView: Bool {
        guard mode != .off, deviceConfirmedAt != nil, let calendarID else { return false }
        if let macViewCalendarID { return macViewCalendarID != calendarID }
        // Older builds recorded lastVerified only after reading back a completed event copy.
        return lastVerified == nil
    }

    init(account: String, mode: PhoneMode) {
        self.account = account
        self.mode = mode
        self.namespace = UUID()
    }
}

func phoneProblem(_ message: String) -> ConnectionCheckError { ConnectionCheckError(message) }

@MainActor
extension CalendarMirror {
    private func phoneStateURL() throws -> URL {
        let support = try FileManager.default.url(for: .applicationSupportDirectory, in: .userDomainMask,
                                                appropriateFor: nil, create: false)
        return support.appendingPathComponent("Outlook Calendar Bridge/state/iphone-calendar.json")
    }

    func phoneState() throws -> PhoneCalendarState? {
        let path = try phoneStateURL()
        guard FileManager.default.fileExists(atPath: path.path) else { return nil }
        return try JSONDecoder().decode(PhoneCalendarState.self, from: Data(contentsOf: path))
    }

    func savePhoneState(_ state: PhoneCalendarState) throws {
        let path = try phoneStateURL()
        try JSONEncoder().encode(state).write(to: path, options: .atomic)
        try FileManager.default.setAttributes([.posixPermissions: 0o600], ofItemAtPath: path.path)
    }

    func iCloudSource(_ source: EKSource) -> Bool {
        !source.isDelegate && (source.sourceType == .mobileMe ||
            (source.sourceType == .calDAV && source.title.caseInsensitiveCompare("iCloud") == .orderedSame))
    }

    func phoneDestination(id: String?, sourceID: String?) throws -> EKCalendar {
        guard hasAccess else { throw CalendarMirrorError.accessRequired }
        guard let id, let calendar = store.calendar(withIdentifier: id), let source = calendar.source,
              source.sourceIdentifier == sourceID, iCloudSource(source),
              calendar.allowsContentModifications, !calendar.isSubscribed else {
            throw phoneProblem("The linked iCloud calendar is unavailable or read-only. Check the calendar in iCloud and on this Mac.")
        }
        return calendar
    }

    // Persist consent before EventKit work. A failed downgrade or removal must never resume the previous detail level.
    func syncPhone(account: String, choosing mode: PhoneMode? = nil, action: PhoneAction = .check) throws -> PhoneCalendarState? {
        if mode == nil, try phoneState() == nil { return nil }
        let lockURL = try phoneStateURL().deletingLastPathComponent().appendingPathComponent("iphone-calendar.lock")
        let fd = open(lockURL.path, O_RDWR | O_CREAT, S_IRUSR | S_IWUSR)
        guard fd >= 0 else { throw phoneProblem("The bridge could not save iPhone settings on this Mac.") }
        defer { close(fd) }
        guard flock(fd, LOCK_EX | LOCK_NB) == 0 else { throw phoneProblem("Another sync is finishing. Try again in a moment.") }

        let saved = try phoneState()
        if saved == nil && (mode ?? .off) == .off { return nil }
        var state: PhoneCalendarState
        if let saved, saved.account == account || mode == .off || (mode == nil && saved.mode == .off) {
            state = saved
        } else {
            let released = saved.map { $0.mode == .off && !$0.needsUpdate && $0.items.isEmpty &&
                ($0.previous ?? []).isEmpty && $0.pairing == nil } ?? true
            guard let mode, mode != .off, !account.isEmpty, released else {
                throw phoneProblem("The Outlook account changed. Turn off the previous iPhone calendar before connecting another account.")
            }
            state = PhoneCalendarState(account: account, mode: mode)
        }
        if state.mode != .off, state.macViewCalendarID == nil, state.deviceConfirmedAt != nil,
           state.lastVerified != nil, let calendarID = state.calendarID {
            state.macViewCalendarID = calendarID
            try savePhoneState(state)
        }
        if let mode, saved == nil || mode != state.mode || saved?.account != state.account {
            if state.mode == .off { state.macViewCalendarID = nil }
            state.mode = mode
            state.needsUpdate = true
            state.lastVerified = nil
            try savePhoneState(state)
        }
        if action == .removePrevious {
            try removePreviousPhoneCopies(&state)
            return state
        }
        if state.mode == .off, let pairing = state.pairing {
            try removePhoneCheck(pairing)
            state.pairing = nil
            try savePhoneState(state)
        }
        if state.mode == .off && !state.needsUpdate { return state }
        if state.mode == .off && state.calendarID == nil {
            state.needsUpdate = false
            try savePhoneState(state)
            return state
        }

        if state.awaitingDevice {
            if state.archiveUnconfirmedCalendar() || !state.needsUpdate || state.lastVerified != nil {
                state.needsUpdate = true
                state.lastVerified = nil
                try savePhoneState(state)
            }
            guard hasAccess else { throw CalendarMirrorError.accessRequired }
            try advancePhoneSetup(&state, action: action)
            if state.awaitingDevice { return state }
        }
        if case let .confirmMacView(calendarID) = action {
            guard state.mode != .off, state.deviceConfirmedAt != nil, state.calendarID == calendarID else {
                throw phoneProblem("The iPhone calendar changed. Review the calendar shown in setup and try again.")
            }
            if state.macViewCalendarID != calendarID {
                state.macViewCalendarID = calendarID
                try savePhoneState(state)
            }
        }
        // Every refresh path must stop before copying events until the Mac view is configured.
        if state.awaitingMacView { return state }
        let snapshot = state.mode == .off ? nil : try latestSnapshot()
        guard snapshot == nil || (!account.isEmpty && snapshot?.accountKey == account && state.account == account) else {
            throw phoneProblem("Refresh Outlook for this work account before syncing to iCloud.")
        }
        store.reset()
        let calendar = try phoneDestination(id: state.calendarID, sourceID: state.sourceID)
        let projection = try PhoneProjection(snapshot, mode: state.mode, namespace: state.namespace)
        let windows = Set([state.window, state.pendingWindow, projection.window].compactMap { $0 })
        if projection.window != nil && state.pendingWindow != projection.window {
            state.pendingWindow = projection.window
            try savePhoneState(state)
        }
        let dates = CalendarDates(self)
        do {
            var copies = try phoneItems(in: calendar, state: state, windows: windows)
            var changed = false
            for (key, fields) in projection.rows {
                let matches = copies.removeValue(forKey: key) ?? []
                let event = matches.first ?? EKEvent(eventStore: store)
                if matches.isEmpty {
                    event.calendar = calendar
                    event.url = projection.marker(for: key)
                }
                if matches.isEmpty || !dates.values(event).matches(fields) || event.hasNotes ||
                    (state.mode == .busy && event.structuredLocation != nil) {
                    event.structuredLocation = nil
                    event.notes = nil
                    try dates.update(event, fields: fields)
                    try store.save(event, span: .thisEvent, commit: false)
                    changed = true
                }
                for duplicate in matches.dropFirst() {
                    try store.remove(duplicate, span: .thisEvent, commit: false)
                    changed = true
                }
            }
            for stale in copies.values.joined() {
                try store.remove(stale, span: .thisEvent, commit: false)
                changed = true
            }
            if changed { try store.commit() }
        } catch {
            store.reset()
            throw error
        }
        store.reset()
        let confirmedCalendar = try phoneDestination(id: state.calendarID, sourceID: state.sourceID)
        let actual = try phoneItems(in: confirmedCalendar, state: state, windows: windows)
        let matches = actual.count == projection.rows.count && projection.rows.allSatisfy { key, fields in
            guard let group = actual[key], group.count == 1, let event = group.first else { return false }
            return dates.values(event).matches(fields) && !event.hasNotes &&
                (state.mode != .busy || event.structuredLocation == nil)
        }
        guard matches else { throw phoneProblem("Apple Calendar has not confirmed every iCloud copy yet. Sync Now will check again.") }
        state.items = actual.compactMapValues { $0.first?.calendarItemIdentifier }
        state.window = projection.window
        state.pendingWindow = nil
        state.lastVerified = Date()
        state.displayTitle = confirmedCalendar.title
        state.needsUpdate = false
        try savePhoneState(state)
        return state
    }

    private func removePreviousPhoneCopies(_ state: inout PhoneCalendarState) throws {
        while let old = state.previous?.first {
            store.reset()
            let calendar = try phoneDestination(id: old.calendarID, sourceID: old.sourceID)
            guard old.calendarID != state.calendarID else { throw CalendarMirrorError.invalidSnapshot }
            if let test = old.pendingTest {
                guard test.calendarID == old.calendarID, test.sourceID == old.sourceID else {
                    throw CalendarMirrorError.invalidSnapshot
                }
                try removePhoneCheck(test)
            }
            var prior = state
            prior.items = old.items
            let windows = Set([old.window, old.pendingWindow].compactMap { $0 })
            do {
                let owned = try phoneItems(in: calendar, state: prior, windows: windows)
                for event in owned.values.joined() { try store.remove(event, span: .thisEvent, commit: false) }
                if !owned.isEmpty { try store.commit() }
            } catch { store.reset(); throw error }
            store.reset()
            let check = try phoneDestination(id: old.calendarID, sourceID: old.sourceID)
            if let test = old.pendingTest, try phoneCheckEvent(test, in: check) != nil {
                throw phoneProblem("The previous test is still visible in Apple Calendar. Its cleanup can be retried.")
            }
            guard try phoneItems(in: check, state: prior, windows: windows).isEmpty else {
                throw phoneProblem("The previous calendar still contains bridge copies. Check its iCloud access and try again.")
            }
            state.previous?.removeFirst()
            try savePhoneState(state)
        }
    }

    private func phoneItems(in calendar: EKCalendar, state: PhoneCalendarState,
                            windows: Set<DateInterval>) throws -> [String: [EKEvent]] {
        var found = [String: EKEvent]()
        for window in calendarQueryWindows(Array(windows)) {
            let query = store.predicateForEvents(withStart: window.start.addingTimeInterval(-172800),
                                                 end: window.end.addingTimeInterval(172800), calendars: [calendar])
            for event in store.events(matching: query) { found[event.calendarItemIdentifier] = event }
        }
        for (key, id) in state.items {
            if found[id] == nil, let saved = store.calendarItem(withIdentifier: id) as? EKEvent,
               saved.calendar.calendarIdentifier == calendar.calendarIdentifier { found[id] = saved }
            if let event = found[id], PhoneProjection.key(event.url, namespace: state.namespace) != key {
                throw phoneProblem("An iPhone copy lost its bridge identifier. Check the Outlook (iPhone) calendar before retrying.")
            }
        }
        var managed = [String: [EKEvent]]()
        for event in found.values {
            guard let key = PhoneProjection.key(event.url, namespace: state.namespace) else { continue }
            guard !event.hasAttendees, !event.hasRecurrenceRules, !event.isDetached else {
                throw phoneProblem("A bridge copy gained guests or a repeat rule. Move that meeting out of Outlook (iPhone), then sync again.")
            }
            managed[key, default: []].append(event)
        }
        return managed
    }
}

struct PhoneProjection {
    let namespace: UUID
    let window: DateInterval?
    let rows: [String: CalendarFields]

    init(_ snapshot: OutlookSnapshot?, mode: PhoneMode, namespace: UUID) throws {
        self.namespace = namespace
        guard mode != .off, let snapshot else { window = nil; rows = [:]; return }
        let iso = ISO8601DateFormatter()
        guard let start = iso.date(from: snapshot.windowStart), let end = iso.date(from: snapshot.windowEnd),
              start < end, iso.date(from: snapshot.fetchedAt) != nil else { throw CalendarMirrorError.invalidSnapshot }
        window = DateInterval(start: start, end: end)
        let salt = SymmetricKey(data: Data(namespace.uuidString.utf8))
        // Outlook can return identical nominal dates for a one-day, all-day event.
        var gregorian = Calendar(identifier: .gregorian)
        gregorian.timeZone = TimeZone(secondsFromGMT: 0)!
        let day = DateFormatter()
        day.locale = Locale(identifier: "en_US_POSIX")
        day.calendar = gregorian
        day.timeZone = gregorian.timeZone
        day.dateFormat = "yyyyMMdd"
        var projected = [String: CalendarFields]()
        for event in snapshot.events {
            guard var fields = mode.fields(for: event) else { continue }
            guard Self.isDigest(event.uid) else { throw CalendarMirrorError.invalidSnapshot }
            if fields.allDay && fields.end == fields.start {
                guard let date = day.date(from: fields.start), let end = gregorian.date(byAdding: .day, value: 1, to: date) else {
                    throw CalendarMirrorError.invalidSnapshot
                }
                fields = CalendarFields(title: fields.title, location: fields.location, start: fields.start,
                                        end: day.string(from: end), allDay: true, free: fields.free, reminder: fields.reminder)
            }
            let digest = HMAC<SHA256>.authenticationCode(for: Data(event.uid.utf8), using: salt)
            let key = Data(digest).map { String(format: "%02x", $0) }.joined()
            guard projected.updateValue(fields, forKey: key) == nil else { throw CalendarMirrorError.invalidSnapshot }
        }
        rows = projected
    }

    private static func isDigest(_ value: String) -> Bool {
        value.utf8.count == 64 && value.utf8.allSatisfy { (48...57).contains($0) || (97...102).contains($0) }
    }

    func marker(for key: String) -> URL? {
        URL(string: "x-outlook-calendar-bridge://phone/\(namespace.uuidString.lowercased())/\(key)")
    }

    static func key(_ url: URL?, namespace: UUID) -> String? {
        guard let url, url.scheme == "x-outlook-calendar-bridge", url.host == "phone",
              url.pathComponents.count == 3, url.pathComponents[1] == namespace.uuidString.lowercased(),
              isDigest(url.lastPathComponent) else { return nil }
        return url.lastPathComponent
    }
}
