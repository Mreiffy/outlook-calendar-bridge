import Foundation

@main
struct PreviousInstallCheck {
    @MainActor static func main() throws {
        let folder = FileManager.default.temporaryDirectory.appendingPathComponent(UUID().uuidString)
        defer { try? FileManager.default.removeItem(at: folder) }
        func add(_ name: String) throws {
            try FileManager.default.createDirectory(at: folder.appendingPathComponent(name), withIntermediateDirectories: true)
        }
        try add("")
        precondition(SupportFolder.name(in: folder) == "Syncalo")
        try add(SupportFolder.earlier)
        precondition(SupportFolder.name(in: folder) == "Outlook Calendar Bridge")
        try add("Syncalo")
        precondition(SupportFolder.name(in: folder) == "Syncalo")

        let suite = "syncalo-check-" + UUID().uuidString
        let settings = UserDefaults(suiteName: suite)!
        defer { settings.removePersistentDomain(forName: suite) }
        func linked(_ calendar: String, synced: TimeInterval?) throws -> [String: Any] {
            let binding = CalendarMirror.Binding(calendarID: calendar, lastSync: synced.map(Date.init(timeIntervalSince1970:)))
            return [CalendarMirror.bindingKey: try JSONEncoder().encode(binding), "syncAlerts": true,
                    "NSWindow Frame setup": "1 2 3 4", "AppleLanguages": ["da"]]
        }
        func calendar() -> String? {
            settings.data(forKey: CalendarMirror.bindingKey)
                .flatMap { try? JSONDecoder().decode(CalendarMirror.Binding.self, from: $0) }?.calendarID
        }

        let first = try linked("work", synced: 1000), later = try linked("newer", synced: 2000)

        // A first install has nothing to carry over.
        precondition(!PreviousInstall.carryOver(nil, into: settings))
        precondition(calendar() == nil)
        precondition(PreviousInstall.carryOver(first, into: settings))
        precondition(calendar() == "work" && settings.bool(forKey: "syncAlerts"))
        precondition(settings.persistentDomain(forName: suite)?["NSWindow Frame setup"] == nil)
        precondition(settings.persistentDomain(forName: suite)?["AppleLanguages"] == nil)

        // Later choices belong to Syncalo. Disconnecting must not bring the old calendar back.
        settings.set(false, forKey: "syncAlerts")
        settings.removeObject(forKey: CalendarMirror.bindingKey)
        precondition(!PreviousInstall.carryOver(first, into: settings))
        precondition(calendar() == nil && !settings.bool(forKey: "syncAlerts"))

        // Someone went back to Calendar Bridge for a while.
        precondition(PreviousInstall.carryOver(later, into: settings))
        precondition(calendar() == "newer")

        // An account without a linked calendar is carried over once.
        settings.removePersistentDomain(forName: suite)
        precondition(PreviousInstall.carryOver(["microsoftCalendarApproval": Data([1])], into: settings))
        settings.removeObject(forKey: "microsoftCalendarApproval")
        precondition(!PreviousInstall.carryOver(["microsoftCalendarApproval": Data([1])], into: settings))
        precondition(settings.data(forKey: "microsoftCalendarApproval") == nil)

        let check = PhonePairing(calendarID: "c", sourceID: "s")
        precondition(check.isOurs(check.title) && check.isOurs("Bridge check " + check.token.uuidString.prefix(6)))
        precondition(!check.isOurs("Lunch") && !check.isOurs(nil))
        // Events already in people's calendars carry this address. It cannot follow the product name.
        precondition(check.marker.scheme == "x-outlook-calendar-bridge")
        print("Verified settings, sync records and iPhone checks carried over from Calendar Bridge.")
    }
}
