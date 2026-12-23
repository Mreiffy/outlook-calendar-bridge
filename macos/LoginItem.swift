import AppKit
import ServiceManagement
import SwiftUI

protocol LoginRegistration {
    var status: SMAppService.Status { get }
    func register() throws
    func unregister() async throws
}

extension SMAppService: LoginRegistration {}

@MainActor
final class LoginItem: ObservableObject {
    private let service: LoginRegistration
    @Published private(set) var status: SMAppService.Status
    @Published private(set) var changing = false
    @Published private(set) var failure: String?

    init(service: LoginRegistration = SMAppService.mainApp) {
        self.service = service
        status = service.status
    }

    var enabled: Bool { status == .enabled }

    // macOS reports notFound for an app it has never registered, so a first-time user starts there.
    private var off: Bool { status == .notRegistered || status == .notFound }

    var diagnostic: String {
        switch status {
        case .enabled: return "enabled"
        case .notRegistered: return "off"
        case .requiresApproval: return "requiresApproval"
        default: return "unavailable"
        }
    }

    var guidance: String? {
        switch status {
        case .requiresApproval:
            return "Allow Calendar Bridge in System Settings → General → Login Items & Extensions."
        default:
            return failure
        }
    }

    // macOS owns this preference. Never restore an old value after reconnecting.
    func refresh() {
        let current = service.status
        if status != current {
            status = current
            failure = nil
        }
    }

    func setEnabled(_ desired: Bool) async {
        guard !changing else { return }
        refresh()
        failure = nil
        if desired {
            // A disabled item may already be registered and awaiting user approval.
            guard off else { return }
        } else {
            guard status == .enabled || status == .requiresApproval else { return }
        }
        changing = true
        defer { changing = false }
        do {
            if desired { try service.register() }
            else { try await service.unregister() }
        } catch {
            // A concurrent System Settings change can also report an error.
            // Re-read the service before deciding what to show.
            refresh()
            if desired ? enabled : off { return }
        }
        refresh()
        if desired ? !enabled : !off {
            failure = status == .notFound ? "Open Calendar Bridge from Applications, then try again."
                : "macOS couldn’t change Open at Login. Check Login Items in System Settings."
        }
    }

    static func isLoginLaunch(_ event: NSAppleEventDescriptor?) -> Bool {
        guard let event, event.eventID == kAEOpenApplication else { return false }
        return event.paramDescriptor(forKeyword: keyAEPropData)?.enumCodeValue == keyAELaunchedAsLogInItem
    }
}

struct LoginItemControl: View {
    @ObservedObject var login: LoginItem
    var inMenu = false

    private var toggle: some View {
        Toggle("Open at Login", isOn: Binding(
            get: { login.enabled },
            set: { value in Task { await login.setEnabled(value) } }
        ))
        .disabled(login.changing || login.status == .requiresApproval)
        .help("Start Calendar Bridge automatically when you sign in to this Mac.")
    }

    private var settings: some View {
        Button("Open Login Items…") { SMAppService.openSystemSettingsLoginItems() }
    }

    var body: some View {
        Group {
            if inMenu {
                toggle
                if login.guidance != nil { settings }
            } else {
                VStack(alignment: .leading, spacing: 5) {
                    HStack {
                        toggle.toggleStyle(.switch).controlSize(.small)
                        Spacer()
                        if login.guidance != nil { settings }
                    }
                    Text(login.guidance ?? "Start syncing when you sign in to this Mac. You can close this window.")
                        .font(.callout).foregroundStyle(.secondary).fixedSize(horizontal: false, vertical: true)
                }
            }
        }
        .onAppear { login.refresh() }
    }
}
