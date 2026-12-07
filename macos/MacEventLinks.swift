import CryptoKit
import EventKit
import Foundation

enum MacEventURL {
    static func destination(join: String?, outlook event: String?) -> URL? {
        https(join) ?? outlook(event)
    }

    static func https(_ text: String?) -> URL? {
        guard let text, !text.contains("\\"), text.rangeOfCharacter(from: .whitespacesAndNewlines) == nil,
              text.rangeOfCharacter(from: .controlCharacters) == nil,
              let parts = URLComponents(string: text), parts.scheme?.lowercased() == "https",
              let host = parts.host, !host.isEmpty, parts.user == nil, parts.password == nil,
              parts.port == nil || parts.port == 443 else { return nil }
        return parts.url
    }

    static func outlook(_ text: String?) -> URL? {
        guard let url = https(text), let host = url.host?.lowercased(),
              ["outlook.office365.com", "outlook.office.com", "outlook.live.com", "outlook.cloud.microsoft"].contains(host)
        else { return nil }
        return url
    }

    static func isUID(_ value: String) -> Bool {
        value.utf8.count == 64 && value.utf8.allSatisfy { (48...57).contains($0) || (97...102).contains($0) }
    }

    static func legacyUID(_ url: URL?) -> String? {
        guard let url, url.scheme == "x-outlook-calendar-bridge", url.host == "event",
              url.user == nil, url.password == nil, url.port == nil, url.query == nil, url.fragment == nil
        else { return nil }
        let uid = String(url.path.dropFirst())
        return isUID(uid) ? uid : nil
    }

    // A new EventKit item gets its permanent local identifier only after it is saved.
    // This lets a subsequent sync recover an interrupted first save before the link index exists.
    static func provisional(_ uid: String) throws -> URL {
        guard isUID(uid), let url = URL(string: "x-outlook-calendar-bridge://event/\(uid)") else {
            throw CalendarMirrorError.invalidSnapshot
        }
        return url
    }
}

struct MacEventLinks: Codable {
    struct Entry: Codable, Equatable {
        let uid: String
        let managed: Set<String>
    }

    let calendarID: String
    let accountKey: String?
    var entries: [String: Entry] = [:]

    func uid(id: String, url: URL?) -> String? {
        MacEventURL.legacyUID(url) ?? entries[id]?.uid
    }

    static func hash(_ url: URL?) -> String? {
        url.map { SHA256.hash(data: Data($0.absoluteString.utf8)).map { String(format: "%02x", $0) }.joined() }
    }

    func ownsURL(id: String, uid: String, current: URL?) -> Bool {
        guard let current else { return true }
        if let legacy = MacEventURL.legacyUID(current) { return legacy == uid }
        guard let entry = entries[id], entry.uid == uid, let digest = Self.hash(current) else { return false }
        return entry.managed.contains(digest)
    }

    @MainActor
    mutating func publish(_ pairs: [(OutlookSnapshot.Event, EKEvent)], removing ids: Set<String>,
                          at file: URL, store: EKEventStore) throws {
        let original = entries
        for id in ids { entries.removeValue(forKey: id) }
        var updates: [(EKEvent, URL?)] = []
        var finished = entries
        for (row, event) in pairs {
            let id = event.calendarItemIdentifier
            let current = event.url
            let desired = MacEventURL.destination(join: row.joinLink, outlook: row.link)
            let owned = ownsURL(id: id, uid: row.uid, current: current)
            var hashes = Set<String>()
            if owned, let hash = Self.hash(desired) { hashes.insert(hash) }
            finished[id] = Entry(uid: row.uid, managed: hashes)
            if owned, current != desired {
                // Recognize either side of the EventKit commit if the app exits mid-update.
                if let hash = Self.hash(current) { hashes.insert(hash) }
                updates.append((event, desired))
            }
            entries[id] = Entry(uid: row.uid, managed: hashes)
        }
        if entries != original { try save(to: file) }
        for (event, destination) in updates {
            event.url = destination
            try store.save(event, span: .thisEvent, commit: false)
        }
        if !updates.isEmpty { try store.commit() }
        if entries != finished {
            entries = finished
            try save(to: file)
        }
    }

    private func save(to file: URL) throws {
        try JSONEncoder().encode(self).write(to: file, options: .atomic)
        try FileManager.default.setAttributes([.posixPermissions: 0o600], ofItemAtPath: file.path)
    }
}

extension CalendarMirror {
    func eventLinks(in calendar: EKCalendar, account: String?) throws -> MacEventLinks {
        let file = try dataURL("mac-event-links.json")
        guard FileManager.default.fileExists(atPath: file.path) else {
            return MacEventLinks(calendarID: calendar.calendarIdentifier, accountKey: account)
        }
        let index = try JSONDecoder().decode(MacEventLinks.self, from: Data(contentsOf: file))
        guard index.calendarID == calendar.calendarIdentifier,
              index.accountKey == nil || account == nil || index.accountKey == account else {
            throw CalendarMirrorError.linkedCalendarUnavailable
        }
        return index
    }
}
