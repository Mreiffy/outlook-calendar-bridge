import AppKit
import SwiftUI
#if SIGNED_UPDATES
import Sparkle
#endif

struct CommunityRelease: Decodable {
    let tag_name: String
    let draft: Bool
    let assets: [Asset]
    struct Asset: Decodable {
        let name: String
        let state: String
    }

    // GitHub redirects this address if the repository is renamed.
    static let home = "https://github.com/Mreiffy/outlook-calendar-bridge"
    static func latest(in releases: [CommunityRelease], installed: String) -> String? {
        releases.compactMap { release -> String? in
            guard !release.draft, release.tag_name.range(of: #"^v[0-9]+\.[0-9]+\.[0-9]+$"#, options: .regularExpression) != nil,
                  release.assets.contains(where: { $0.name == "Syncalo.dmg" && $0.state == "uploaded" }) else { return nil }
            let version = String(release.tag_name.dropFirst())
            return version.compare(installed, options: .numeric) == .orderedDescending ? version : nil
        }.max { $0.compare($1, options: .numeric) == .orderedAscending }
    }
}

@MainActor
final class UpdateService: ObservableObject {
    static let version = Bundle.main.object(forInfoDictionaryKey: "CFBundleShortVersionString") as? String ?? "development"
    @Published var checking = false
    @Published var message: String?
    @Published var version: String?
    #if SIGNED_UPDATES
    private lazy var controller = SPUStandardUpdaterController(startingUpdater: true, updaterDelegate: nil, userDriverDelegate: nil)
    var automatic: Bool { controller.updater.automaticallyChecksForUpdates }
    func setAutomatic(_ enabled: Bool) {
        controller.updater.automaticallyChecksForUpdates = enabled
        controller.updater.automaticallyDownloadsUpdates = enabled
        objectWillChange.send()
    }
    func start() { _ = controller }
    func check() { controller.checkForUpdates(nil) }
    #else
    private let preference = "checkCommunityReleases"
    private let lastCheck = "lastCommunityCheck"
    private var watch: Task<Void, Never>?
    var automatic: Bool { UserDefaults.standard.bool(forKey: preference) }
    func setAutomatic(_ enabled: Bool) {
        UserDefaults.standard.set(enabled, forKey: preference)
        objectWillChange.send()
        start()
    }
    func start() {
        watch?.cancel()
        guard automatic else { return }
        watch = Task { [weak self] in
            while !Task.isCancelled {
                guard let key = self?.lastCheck else { return }
                let last = UserDefaults.standard.object(forKey: key) as? Date ?? .distantPast
                if Date().timeIntervalSince(last) >= 86400 { self?.check() }
                do { try await Task.sleep(for: .seconds(3600)) } catch { return }
            }
        }
    }
    func check() {
        guard !checking else { return }
        checking = true
        message = nil
        Task {
            defer { checking = false }
            do {
                let url = URL(string: "https://api.github.com/repos/Mreiffy/outlook-calendar-bridge/releases?per_page=10")!
                let session = URLSession(configuration: .ephemeral)
                defer { session.finishTasksAndInvalidate() }
                var request = URLRequest(url: url, timeoutInterval: 20)
                request.setValue("Syncalo", forHTTPHeaderField: "User-Agent")
                let (data, response) = try await session.data(for: request)
                guard (response as? HTTPURLResponse)?.statusCode == 200 else { throw URLError(.badServerResponse) }
                let releases = try JSONDecoder().decode([CommunityRelease].self, from: data)
                version = CommunityRelease.latest(in: releases, installed: Self.version)
                if version == nil { message = "You’re up to date." }
                UserDefaults.standard.set(Date(), forKey: lastCheck)
            } catch { message = "Couldn’t check GitHub. Try again later." }
        }
    }
    #endif
}

struct UpdateControls: View {
    @ObservedObject var service: UpdateService
    var body: some View {
        VStack(alignment: .leading, spacing: 10) {
            HStack {
                Text("Syncalo \(UpdateService.version)").font(.headline)
                Spacer()
                Button(service.checking ? "Checking…" : "Check for Updates") { service.check() }.disabled(service.checking)
            }
            #if SIGNED_UPDATES
            Toggle("Automatically check for and download signed updates", isOn: Binding(get: { service.automatic }, set: service.setAutomatic))
            #else
            Toggle("Check GitHub daily for new previews", isOn: Binding(get: { service.automatic }, set: service.setAutomatic))
            Text("Only the public release list is requested. You choose when to install an update.")
                .font(.callout).foregroundStyle(.secondary)
            if let version = service.version {
                Link("View version \(version) on GitHub", destination: URL(string: CommunityRelease.home + "/releases/tag/v" + version)!)
            } else if let message = service.message { Text(message).font(.callout) }
            #endif
        }
    }
}

struct AboutSettingsView: View {
    @ObservedObject var service: UpdateService
    @Environment(\.dismiss) private var dismiss
    var body: some View {
        VStack(alignment: .leading, spacing: 16) {
            UpdateControls(service: service)
            Divider()
            Label("Your calendar data", systemImage: "lock").font(.headline)
            Text("Syncalo syncs directly with Microsoft. It stores a local calendar copy on this Mac. If you turn on the iPhone copy, the selected details also go to iCloud.").fixedSize(horizontal: false, vertical: true)
            Text("Private availability sends times to Outlook as Busy. Keep your Mac awake for new changes to sync.").fixedSize(horizontal: false, vertical: true)
            HStack {
                ForEach(["Privacy", "Terms"], id: \.self) { document in
                    Button(document) {
                        if let url = Bundle.main.url(forResource: document.uppercased(), withExtension: "txt") {
                            NSWorkspace.shared.open(url)
                        }
                    }
                }
                Spacer()
                Button("Done") { dismiss() }.keyboardShortcut(.cancelAction)
            }
        }.frame(width: 425).padding(24)
    }
}
