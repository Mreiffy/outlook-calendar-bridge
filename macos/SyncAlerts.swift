import AppKit
import Foundation
import SwiftUI
import UserNotifications

/// Decides when silence would mislead someone who relies on Syncalo.
struct SyncHealth {
    static let patience: TimeInterval = 2 * 3600
    static let day: TimeInterval = 24 * 3600
    static let catchUp: TimeInterval = 600

    let lastSuccess: Date?
    /// Time spent asleep or closed is expected. Count from the last wake or launch.
    let awakeSince: Date
    let needsUser: Bool
    let lastAlert: Date?

    func stopped(at now: Date) -> Bool {
        let awake = now.timeIntervalSince(awakeSince)
        if needsUser || min(awake, now.timeIntervalSince(lastSuccess ?? .distantPast)) >= Self.patience { return true }
        // A laptop opened for an hour at a time still has to hear about it.
        guard let lastSuccess else { return false }
        return now.timeIntervalSince(lastSuccess) >= Self.day && awake >= Self.catchUp
    }

    /// One alert for each interruption. The next successful sync arms it again.
    func shouldAlert(at now: Date) -> Bool {
        guard stopped(at: now) else { return false }
        guard let lastAlert else { return true }
        guard let lastSuccess else { return false }
        return lastAlert < lastSuccess
    }
}

/// Remembers which overlaps were already reported. Each entry expires with its meeting.
struct OverlapMemory: Codable, Equatable {
    private(set) var seen: [String: Date]?

    /// The first list is a baseline, so turning alerts on does not announce old double bookings.
    mutating func news(in overlaps: [WorkOverlap], at now: Date) -> [WorkOverlap] {
        let known = seen
        seen = (known ?? [:]).filter { $0.value > now }
        for overlap in overlaps { seen?[overlap.id] = overlap.end }
        guard let known else { return [] }
        return overlaps.filter { known[$0.id] == nil }
    }
}

@MainActor
final class SyncAlerts: NSObject, ObservableObject, UNUserNotificationCenterDelegate {
    @Published private(set) var enabled = UserDefaults.standard.bool(forKey: "syncAlerts")
    @Published private(set) var blocked = false
    @Published private(set) var asking = false
    private let preference = "syncAlerts"
    private let memoryKey = "reportedOverlaps"
    private let alertKey = "lastStoppedAlert"

    /// Until macOS will show an alert, nothing may be recorded as reported.
    private var ready: Bool { enabled && !asking && !blocked }

    var lastAlert: Date? { UserDefaults.standard.object(forKey: alertKey) as? Date }

    /// Settings from Calendar Bridge can arrive after this object exists.
    func reload() { enabled = UserDefaults.standard.bool(forKey: preference) }

    func start() {
        UNUserNotificationCenter.current().delegate = self
        if enabled { Task { await askPermission() } }
    }

    func refresh() async {
        guard enabled, !asking else { return }
        blocked = await UNUserNotificationCenter.current().notificationSettings().authorizationStatus == .denied
    }

    func setEnabled(_ desired: Bool) async {
        // Show the choice at once. macOS can wait a long time for an answer to its own prompt.
        enabled = desired
        UserDefaults.standard.set(desired, forKey: preference)
        UserDefaults.standard.removeObject(forKey: memoryKey)
        if desired { await askPermission() } else { blocked = false }
    }

    // macOS asks once and then repeats the saved answer. A later change happens in System Settings.
    private func askPermission() async {
        guard !asking else { return }
        asking = true
        let allowed = try? await UNUserNotificationCenter.current().requestAuthorization(options: [.alert, .sound])
        asking = false
        blocked = enabled && allowed != true
    }

    func forget() {
        for key in [memoryKey, alertKey] { UserDefaults.standard.removeObject(forKey: key) }
    }

    func report(_ overlaps: [WorkOverlap]) {
        guard ready else { return }
        var memory = UserDefaults.standard.data(forKey: memoryKey)
            .flatMap { try? JSONDecoder().decode(OverlapMemory.self, from: $0) } ?? OverlapMemory()
        let before = memory
        let news = memory.news(in: overlaps, at: Date())
        if memory != before, let data = try? JSONEncoder().encode(memory) {
            UserDefaults.standard.set(data, forKey: memoryKey)
        }
        if news.count > 3 {
            post(id: "overlaps", title: "Work booked over personal time",
                 body: "\(news.count) work meetings now overlap your personal calendar. Open Syncalo to review them.")
        } else {
            for overlap in news { post(id: overlap.id, title: "Work booked over personal time", body: overlap.sentence) }
        }
    }

    func report(_ health: SyncHealth, reason: String) {
        guard ready, health.shouldAlert(at: Date()) else { return }
        UserDefaults.standard.set(Date(), forKey: alertKey)
        post(id: "stopped", title: "Calendar sync has stopped", body: reason)
    }

    func resolved() {
        UNUserNotificationCenter.current().removeDeliveredNotifications(withIdentifiers: ["stopped"])
    }

    private func post(id: String, title: String, body: String) {
        let content = UNMutableNotificationContent()
        content.title = title
        content.body = body
        content.sound = .default
        let request = UNNotificationRequest(identifier: id, content: content, trigger: nil)
        Task { try? await UNUserNotificationCenter.current().add(request) }
    }

    // Reply on the calling queue. Syncalo's window can be in front when an alert arrives.
    nonisolated func userNotificationCenter(_ center: UNUserNotificationCenter, willPresent notification: UNNotification,
                                            withCompletionHandler completionHandler: @escaping (UNNotificationPresentationOptions) -> Void) {
        completionHandler([.banner, .sound])
    }
}

struct SyncAlertsControl: View {
    @ObservedObject var alerts: SyncAlerts

    private var caption: String {
        if alerts.enabled && alerts.asking { return "Choose Allow when macOS asks about notifications." }
        if alerts.blocked { return "Allow notifications for Syncalo in System Settings to receive alerts." }
        return "Get a notification if sync stops, or if a work meeting lands on personal time."
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 5) {
            HStack {
                Toggle("Alerts", isOn: Binding(
                    get: { alerts.enabled },
                    set: { value in Task { await alerts.setEnabled(value) } }
                )).toggleStyle(.switch).controlSize(.small)
                Spacer()
                if alerts.blocked {
                    Button("Open Notification Settings…") {
                        if let url = URL(string: "x-apple.systempreferences:com.apple.Notifications-Settings.extension") {
                            NSWorkspace.shared.open(url)
                        }
                    }
                }
            }
            Text(caption)
                .font(.callout).foregroundStyle(.secondary).fixedSize(horizontal: false, vertical: true)
        }
        .onAppear { Task { await alerts.refresh() } }
    }
}
