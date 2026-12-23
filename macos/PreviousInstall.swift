import AppKit
import Foundation

/// Sync records live here. An upgraded Mac keeps the folder it already has, because its
/// receipts are the only proof of which Busy blocks this Mac may change or remove.
/// `support_folder` in bridge.py makes the same choice.
enum SupportFolder {
    static let earlier = "Outlook Calendar Bridge"

    static func name(in library: URL) -> String {
        func exists(_ name: String) -> Bool {
            var folder: ObjCBool = false
            return FileManager.default.fileExists(atPath: library.appendingPathComponent(name).path, isDirectory: &folder) && folder.boolValue
        }
        return exists(earlier) && !exists("Syncalo") ? earlier : "Syncalo"
    }

    private static var library: URL {
        FileManager.default.urls(for: .applicationSupportDirectory, in: .userDomainMask).first
            ?? URL(fileURLWithPath: NSHomeDirectory()).appendingPathComponent("Library/Application Support")
    }
    static var name: String { name(in: library) }
    static var url: URL { library.appendingPathComponent(name) }
}

/// Syncalo was called Calendar Bridge through version 0.8.0 and had a different app ID.
/// macOS gives the new ID empty settings, so the linked calendar has to be carried over.
enum PreviousInstall {
    static let bundleID = "local.outlook-calendar-bridge.app"
    private static let marker = "carriedOverSync"

    static var copies: [NSRunningApplication] {
        NSRunningApplication.runningApplications(withBundleIdentifier: bundleID).filter { !$0.isTerminated }
    }

    static func carryOver() {
        carryOver(UserDefaults.standard.persistentDomain(forName: bundleID), into: .standard)
    }

    /// Runs once, and again only if someone goes back to the earlier app and it syncs.
    @discardableResult
    static func carryOver(_ settings: [String: Any]?, into defaults: UserDefaults) -> Bool {
        guard let settings else { return false }
        let synced = (settings[CalendarMirror.bindingKey] as? Data)
            .flatMap { try? JSONDecoder().decode(CalendarMirror.Binding.self, from: $0) }?.lastSync ?? .distantPast
        if let last = defaults.object(forKey: marker) as? Date, synced <= last { return false }
        for (key, value) in settings where !key.hasPrefix("NS") && !key.hasPrefix("Apple") {
            defaults.set(value, forKey: key)
        }
        defaults.set(synced, forKey: marker)
        return true
    }

    /// Asks the earlier app to quit, as its own Quit command would.
    @MainActor
    static func quit() async -> Bool {
        for app in copies { _ = app.terminate() }
        return await gone()
    }

    /// macOS can announce that an app quit shortly before it leaves the list of running apps.
    @MainActor
    static func gone() async -> Bool {
        for _ in 0..<40 {
            if copies.isEmpty { return true }
            try? await Task.sleep(for: .milliseconds(250))
        }
        return copies.isEmpty
    }
}
