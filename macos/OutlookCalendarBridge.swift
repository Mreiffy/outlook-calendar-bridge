import AppKit
import Foundation
import ServiceManagement
import SwiftUI

private struct BridgeSnapshot: Decodable {
    let account: String?
    let error: String?
    let accountKey: String?
    let twoWay: Bool?
    let probe: ConnectionProbe?
}

private enum BridgeProcessError: LocalizedError {
    case helperUnavailable
    case signInRequired
    case failed(String)

    var errorDescription: String? {
        switch self {
        case .helperUnavailable:
            return "Download Outlook Calendar Bridge again to restore its setup files."
        case .signInRequired:
            return "Microsoft needs a new sign-in. Click Reconnect to resume calendar sync."
        case .failed(let message):
            return message
        }
    }
}

private struct BridgeProcess {
    private func lines(_ arguments: [String]) -> AsyncThrowingStream<String, Error> {
        AsyncThrowingStream { stream in
            let executable = Bundle.main.bundleURL
                .appendingPathComponent("Contents/Helpers/bridge-helper")
            let process = Process()
            let pipe = Pipe()
            process.executableURL = executable
            process.arguments = arguments
            process.standardOutput = pipe
            process.standardError = pipe
            process.standardInput = FileHandle.nullDevice

            stream.onTermination = { @Sendable termination in
                if case .cancelled = termination, process.isRunning {
                    process.terminate()
                }
            }
            DispatchQueue.global(qos: .utility).async {
                guard FileManager.default.isExecutableFile(atPath: executable.path) else {
                    stream.finish(throwing: BridgeProcessError.helperUnavailable)
                    return
                }
                do {
                    try process.run()
                    try? pipe.fileHandleForWriting.close()
                    var buffer = Data()
                    var errorOutput = ""
                    while let chunk = try pipe.fileHandleForReading.read(upToCount: 4096), !chunk.isEmpty {
                        buffer.append(chunk)
                        while let newline = buffer.firstIndex(of: 10) {
                            let line = String(decoding: buffer[..<newline], as: UTF8.self)
                            errorOutput = String((errorOutput + "\n" + line).suffix(8_192))
                            stream.yield(line)
                            buffer.removeSubrange(...newline)
                        }
                    }
                    if !buffer.isEmpty {
                        stream.yield(String(decoding: buffer, as: UTF8.self))
                    }
                    process.waitUntilExit()
                    if process.terminationStatus == 0 {
                        stream.finish()
                    } else if ["refresh", "sync-two-way"].contains(arguments.first ?? ""),
                              errorOutput.contains("(Sign-in") || errorOutput.contains("sign-in or calendar fetch timed out") {
                        stream.finish(throwing: BridgeProcessError.signInRequired)
                    } else {
                        stream.finish(throwing: BridgeProcessError.failed(
                            failureMessage(for: arguments.first, output: errorOutput)
                        ))
                    }
                } catch {
                    stream.finish(throwing: error)
                }
            }
        }
    }

    func output(_ arguments: [String]) async throws -> String {
        var result: [String] = []
        for try await line in lines(arguments) {
            result.append(line)
        }
        return result.joined(separator: "\n").trimmingCharacters(in: .whitespacesAndNewlines)
    }

    private func failureMessage(for operation: String?, output: String) -> String {
        let message = output.lowercased()
        if message.contains("aadsts65001") || message.contains("aadsts90094")
            || message.contains("admin approval") || message.contains("consent_required") {
            let scope = operation == "enable-two-way" ? "Calendars.ReadWrite" : "calendar access"
            return "Your Microsoft 365 admin needs to approve \(scope) for Microsoft Graph Command Line Tools. Retry after approval."
        }
        if message.contains("aadsts53003") {
            return "Your organization blocked this sign-in. Ask your Microsoft 365 admin whether Microsoft Graph PowerShell sign-in is allowed."
        }
        if message.contains("different outlook account") || message.contains("account mismatch") {
            return "Enter the primary email address for your Outlook calendar, then choose that same account in Microsoft sign-in."
        }
        if message.contains("primary email address") {
            return "Enter the primary email address of your Microsoft account."
        }
        if operation == "install" {
            return "The Microsoft sign-in components could not be installed. Check your internet connection and try again."
        }
        if operation == "connection-test" {
            if message.contains("gained guests") { return "The temporary appointment changed or gained guests. Check it in Outlook." }
            return "Microsoft could not confirm the test change. Check your connection and calendar write approval, then run the test again."
        }
        if operation == "retire-subscription" {
            return "The local calendar is synced. The earlier subscription service could not be stopped. Refresh again to retry."
        }
        if operation == "enable-two-way" {
            return "Microsoft has not confirmed write access for this account. After approval, click Enable Two-Way Sync again."
        }
        if operation == "sync-two-way" {
            return "Two-way sync could not finish. Your edits are kept on this Mac. Refresh to retry or reconnect to Microsoft."
        }
        if operation == "refresh" {
            return "Outlook could not refresh. The calendar still shows the last successful sync."
        }
        return "Outlook could not connect. Check your Microsoft sign-in and try again."
    }
}

@MainActor
private final class BridgeModel: ObservableObject {
    enum CalendarHelp { case privacy, localCalendar }
    enum Approval: Equatable {
        case view, edit

        var justification: String {
            switch self {
            case .view: return "Please approve delegated Calendars.ReadBasic so I can view my work Outlook calendar in Apple Calendar on my Mac."
            case .edit: return "Please approve delegated Calendars.ReadWrite so I can sync work events between Outlook and Apple Calendar and respond to meeting invitations from my Mac."
            }
        }
    }

    @Published var email = ""
    @Published var notice: String?
    @Published var error: String?
    @Published private(set) var connected = false
    @Published private(set) var twoWay = false
    @Published private(set) var issues: [SyncIssue] = []
    @Published private(set) var meetings: [OutlookSnapshot.Event] = []
    @Published private(set) var syncMessage: String?
    private var accountKey = ""
    private var waitingForSignIn = false
    @Published private(set) var calendar: CalendarMirrorSummary?
    @Published private(set) var loginEnabled = SMAppService.mainApp.status == .enabled
    @Published private(set) var calendarHelp: CalendarHelp?
    @Published private(set) var requestedApproval: Approval?
    @Published private(set) var checks: [ConnectionStep: CheckResult] = [:]
    @Published private(set) var pendingProbe: ConnectionProbe?
    @Published private(set) var lastTestDate = UserDefaults.standard.dictionary(forKey: "lastConnectionTest")?["date"] as? Date
    private var launchTestWindow = ProcessInfo.processInfo.arguments.contains("--test-connection")

    func takeLaunchTestWindow() -> Bool {
        defer { launchTestWindow = false }
        return launchTestWindow
    }

    var statusTitle: String {
        if error != nil { return "Sync needs attention" }
        if !issues.isEmpty { return "Calendar changes need review" }
        if calendar != nil { return twoWay ? "Two-way sync is on" : "Outlook is connected" }
        return connected ? "Finish Apple Calendar setup" : "Connect your Outlook calendar"
    }

    private let process = BridgeProcess()
    private let mirror = CalendarMirror()
    private var refreshLoop: Task<Void, Never>?
    private let legacyKey = "retiredLocalSubscription"

    func start() async {
        guard refreshLoop == nil else { return }
        refreshLoop = Task { [weak self] in
            while !Task.isCancelled {
                do { try await Task.sleep(for: .seconds(300)) } catch { return }
                if let self, self.calendar != nil, !self.waitingForSignIn { await self.refresh() }
            }
        }
        if ProcessInfo.processInfo.arguments.contains("--test-connection") {
            await testConnection()
            return
        }
        do {
            try await loadAccount()
            calendar = mirror.summary
            if connected && !mirror.hasAccess && (twoWay || ProcessInfo.processInfo.arguments.contains("--finish-setup")) {
                try await mirror.requestAccess()
            }
            if connected && mirror.hasAccess { await refresh() }
        } catch {
            report(error)
        }
    }

    func connect() async {
        guard notice == nil else { return }
        error = nil
        let bundlePath = Bundle.main.bundleURL.path
        if bundlePath.hasPrefix("/Volumes/") || bundlePath.contains("/AppTranslocation/") {
            error = "Move Outlook Calendar Bridge into Applications, then open it again."
            return
        }
        let address = email.trimmingCharacters(in: .whitespacesAndNewlines)
        guard address.range(of: #"^[^@\s]+@[^@\s]+\.[^@\s]+$"#, options: .regularExpression) != nil else {
            error = "Enter your primary Outlook work email address."
            return
        }
        notice = "Preparing Microsoft sign-in components…"
        defer { notice = nil }
        do {
            _ = try await process.output(["install"])
            requestedApproval = twoWay ? .edit : .view
            notice = "Sign in with your work account in the Microsoft window…"
            _ = try await process.output(["connect", "--account", address])
            requestedApproval = nil
            try await loadAccount()
            notice = "Waiting for Calendar access…"
            try await mirror.requestAccess()
            if twoWay { try await syncCalendar() } else { try await applyCalendar() }
            registerAtLogin()
        } catch {
            report(error)
        }
    }

    func enableCalendar() async {
        guard notice == nil else { return }
        error = nil
        notice = "Waiting for Calendar access…"
        defer { notice = nil }
        do {
            try await mirror.requestAccess()
            try await syncCalendar()
            registerAtLogin()
        } catch {
            report(error)
        }
    }

    func enableTwoWay() async {
        guard notice == nil else { return }
        error = nil
        requestedApproval = .edit
        notice = "Approve calendar read and write access in Microsoft sign-in…"
        defer { notice = nil }
        do {
            _ = try await process.output(["enable-two-way"])
            requestedApproval = nil
            try await loadAccount()
            notice = "Waiting for Calendar access…"
            try await mirror.requestAccess()
            try await syncCalendar()
            registerAtLogin()
        } catch {
            report(error)
        }
    }

    func refresh(_ decision: SyncDecision? = nil) async {
        guard notice == nil else { return }
        error = nil
        notice = "Refreshing Outlook…"
        defer { notice = nil }
        do {
            try await syncCalendar(decision)
        } catch {
            calendar = mirror.summary
            report(error)
        }
    }

    func openCalendar() {
        if let app = NSWorkspace.shared.urlForApplication(withBundleIdentifier: "com.apple.iCal") {
            NSWorkspace.shared.open(app)
        }
    }

    func openCalendarPrivacy() {
        if let url = URL(string: "x-apple.systempreferences:com.apple.preference.security?Privacy_Calendars") {
            NSWorkspace.shared.open(url)
        }
    }

    func enableLogin() {
        if SMAppService.mainApp.status == .requiresApproval {
            SMAppService.openSystemSettingsLoginItems()
        } else {
            registerAtLogin()
        }
    }

    private func loadAccount() async throws {
        let json = try await process.output(["status"])
        let state = try JSONDecoder().decode(BridgeSnapshot.self, from: Data(json.utf8))
        pendingProbe = state.probe
        if let account = state.account {
            email = account
            accountKey = state.accountKey ?? ""
            twoWay = state.twoWay == true
            connected = true
        } else if state.error != nil {
            error = "Outlook is waiting to connect. Sign in to try again."
        }
    }

    private func syncCalendar(_ decision: SyncDecision? = nil) async throws {
        if let probe = pendingProbe { try? await cleanProbe(probe) }
        if twoWay {
            notice = "Syncing Apple Calendar and Outlook…"
            let capture = try mirror.capture(account: accountKey, decision: decision)
            _ = try await process.output(["sync-two-way"])
            let result = try mirror.finish(capture)
            calendar = result.summary
            meetings = result.meetings
            issues = result.issues
            syncMessage = result.message
            waitingForSignIn = false
            calendarHelp = nil
            UserDefaults.standard.removeObject(forKey: "lastSyncError")
            return
        }
        notice = "Refreshing Outlook…"
        _ = try await process.output(["refresh"])
        try await applyCalendar()
    }

    private func applyCalendar() async throws {
        notice = "Updating Apple Calendar…"
        calendar = try mirror.applySnapshot()
        if !UserDefaults.standard.bool(forKey: legacyKey) {
            _ = try await process.output(["retire-subscription"])
            UserDefaults.standard.set(true, forKey: legacyKey)
        }
        UserDefaults.standard.removeObject(forKey: "lastSyncError")
        waitingForSignIn = false
        calendarHelp = nil
    }

    private func report(_ error: Error) {
        calendarHelp = nil
        if let failure = error as? CalendarMirrorError {
            switch failure {
            case .accessRequired: calendarHelp = .privacy
            case .localSourceUnavailable, .linkedCalendarUnavailable: calendarHelp = .localCalendar
            default: break
            }
        }
        if let failure = error as? BridgeProcessError, case .signInRequired = failure {
            waitingForSignIn = true
        }
        self.error = error.localizedDescription
        let nsError = error as NSError
        var diagnostic = ["phase": notice ?? "Starting bridge", "domain": nsError.domain,
                          "code": String(nsError.code)]
        if error is CalendarMirrorError || error is BridgeProcessError {
            diagnostic["message"] = error.localizedDescription
        }
        UserDefaults.standard.set(diagnostic, forKey: "lastSyncError")
    }

    private func registerAtLogin() {
        let service = SMAppService.mainApp
        if service.status == .notRegistered {
            try? service.register()
        }
        loginEnabled = service.status == .enabled
    }

    private func cleanProbe(_ probe: ConnectionProbe) async throws {
        var localError: Error?
        do { try mirror.removeProbe(probe) } catch { localError = error }
        _ = try await process.output(probe.arguments("remove"))
        if let localError { throw localError }
        _ = try await process.output(probe.arguments("finish"))
        pendingProbe = nil
    }

    func testConnection() async {
        guard notice == nil else { return }
        notice = "Testing your calendar connection…"
        checks = [:]
        defer {
            notice = nil
            for step in ConnectionStep.allCases where checks[step] == nil {
                checks[step] = CheckResult(.skipped, "Complete the checks above to run this step.")
            }
            let completed = Date()
            let states = Dictionary(uniqueKeysWithValues: checks.map { ($0.key.rawValue, $0.value.state.rawValue) })
            UserDefaults.standard.set(["date": completed, "checks": states], forKey: "lastConnectionTest")
            lastTestDate = completed
        }
        let access = mirror.hasAccess
        checks[.calendar] = access ? .init(.passed, "Full Calendar access is on.")
            : .init(.action, "Allow full Calendar access for the bridge, then run the test again.")
        checks[.microsoft] = .init(.running, "Reading your primary calendar from Microsoft…")
        do {
            try await loadAccount()
            calendar = mirror.summary
            guard connected else { throw ConnectionCheckError("Open setup and choose Connect Outlook to sign in.") }
            _ = try await process.output(["refresh"])
            checks[.microsoft] = .init(.passed, "Microsoft confirmed access to your primary calendar.")
        } catch {
            checks[.microsoft] = .init(.action, error.localizedDescription)
            if pendingProbe != nil { checks[.cleanup] = .init(.action, "Cleanup is pending. Reconnect and run the test again.") }
            return
        }
        if let previous = pendingProbe {
            checks[.cleanup] = .init(.running, "Cleaning up the previous test…")
            do { try await cleanProbe(previous) } catch {
                checks[.cleanup] = .init(.action, "Previous cleanup is pending. " + error.localizedDescription)
                return
            }
        }
        guard access else { return }
        if !twoWay {
            checks[.outgoing] = .init(.skipped, "View-only mode. Enable Two-Way Sync to test writes.")
            checks[.cleanup] = .init(.skipped, "View-only testing uses your existing calendar copy.")
            do {
                checks[.incoming] = .init(.running, "Comparing the Outlook download with Apple Calendar…")
                try await applyCalendar()
                let count = try mirror.verifyReadOnlyCopy()
                checks[.incoming] = count == 0
                    ? .init(.skipped, "Outlook returned no events in the sync window. There was nothing to compare.")
                    : .init(.passed, "\(count) Outlook events matched the copy in Apple Calendar.")
            } catch { checks[.incoming] = .init(.action, error.localizedDescription) }
            return
        }
        await testBothDirections()
    }

    private func testBothDirections() async {
        var step = ConnectionStep.incoming
        do {
            let calendarID = try mirror.linkedCalendar().calendarIdentifier
            let token = UUID().uuidString.lowercased()
            checks[step] = .init(.running, "Checking a temporary appointment with no guests…")
            let initial = try await process.output(["connection-test", "start", "--token", token, "--calendar", calendarID])
            let start = try JSONDecoder().decode(ProbeReply.self, from: Data(initial.utf8))
            pendingProbe = start.probe
            _ = try mirror.applyProbe(start, creating: true)
            checks[step] = .init(.passed, "The appointment created in Outlook appeared in Apple Calendar.")
            step = .outgoing
            checks[step] = .init(.running, "Editing the Apple Calendar copy and reading the change back from Microsoft…")
            let edit = try mirror.editProbe(start.probe)
            let id = ["--local-id", edit.id]
            _ = try await process.output(start.probe.arguments("push") + id + ["--location", edit.location])
            checks[step] = .init(.passed, "Microsoft returned the edit saved in Apple Calendar.")
            step = .incoming
            checks[step] = .init(.running, "Editing in Outlook and checking Apple Calendar…")
            let returned = try await process.output(start.probe.arguments("return") + id)
            let reply = try JSONDecoder().decode(ProbeReply.self, from: Data(returned.utf8))
            _ = try mirror.applyProbe(reply, creating: false)
            checks[step] = .init(.passed, "Apple Calendar returned the edit saved in Outlook.")
        } catch { checks[step] = .init(.action, error.localizedDescription) }
        checks[.cleanup] = .init(.running, "Checking both calendars for the temporary appointment…")
        do {
            // A POST that lost its response can still have created a real appointment.
            try await loadAccount()
            if let probe = pendingProbe {
                try await cleanProbe(probe)
                checks[.cleanup] = .init(.passed, "The temporary appointment is gone from both calendars.")
            } else { checks[.cleanup] = .init(.skipped, "No temporary appointment was created.") }
        } catch {
            checks[.cleanup] = .init(.action, "Cleanup is pending and will retry on sync. " + error.localizedDescription)
        }
    }
}

private struct SetupView: View {
    @ObservedObject var model: BridgeModel
    @State private var showMeetings = false
    @Environment(\.openWindow) private var openWindow

    var body: some View {
        VStack(alignment: .leading, spacing: 18) {
            HStack(spacing: 13) {
                Image(systemName: "calendar.badge.clock")
                    .font(.system(size: 30, weight: .medium))
                    .foregroundStyle(Color.accentColor)
                    .accessibilityHidden(true)
                VStack(alignment: .leading, spacing: 4) {
                    Text(model.statusTitle)
                        .font(.title2.weight(.semibold))
                    Text(model.calendar == nil ? "View work events in Apple Calendar on this Mac." : "Find your events under Outlook (On My Mac) in Apple Calendar.")
                        .foregroundStyle(.secondary)
                }
            }

            if model.connected {
                Text(model.email)
                    .font(.body.weight(.medium))
                    .textSelection(.enabled)
                if let calendar = model.calendar {
                    Text("\(calendar.count) events · Last synced \(calendar.lastSync.formatted(date: .abbreviated, time: .shortened))")
                        .font(.callout)
                        .foregroundStyle(.secondary)
                    HStack {
                        Button("Open Apple Calendar") { model.openCalendar() }
                            .buttonStyle(.borderedProminent)
                        Button("Sync Now") { Task { await model.refresh() } }
                        if model.error != nil {
                            Button("Reconnect…") { Task { await model.connect() } }
                        }
                    }
                    .disabled(model.notice != nil)
                    if model.twoWay {
                        Button(model.issues.isEmpty ? "Meetings and Invitations…" : "Review Changes (\(model.issues.count))…") {
                            showMeetings = true
                        }
                        if let message = model.syncMessage {
                            Text(message).font(.callout).foregroundStyle(.secondary)
                        }
                    } else {
                        Button("Enable Two-Way Sync") { Task { await model.enableTwoWay() } }
                            .disabled(model.notice != nil)
                        Text("Optional preview. Sync appointments you add, edit, or delete in Outlook (On My Mac). Microsoft will ask for calendar write access.")
                            .font(.callout).foregroundStyle(.secondary)
                    }
                    if !model.loginEnabled {
                        Button("Open at Login") { model.enableLogin() }
                    }
                } else {
                    Text("Choose Allow Full Access when macOS asks. The bridge uses it to update its own On My Mac calendar.")
                        .fixedSize(horizontal: false, vertical: true)
                    Button("Enable Calendar Sync") { Task { await model.enableCalendar() } }
                        .buttonStyle(.borderedProminent)
                        .disabled(model.notice != nil)
                }
            } else {
                VStack(alignment: .leading, spacing: 6) {
                    Text("Primary Outlook work email")
                        .font(.callout.weight(.medium))
                    TextField("you@example.com", text: $model.email)
                        .textFieldStyle(.roundedBorder)
                        .textContentType(.emailAddress)
                        .accessibilityLabel("Primary Outlook work email")
                        .disabled(model.notice != nil)
                }
                Button("Connect Outlook") { Task { await model.connect() } }
                    .buttonStyle(.borderedProminent)
                    .keyboardShortcut(.defaultAction)
                    .disabled(model.notice != nil || model.email.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty)
                Text("Your first connection downloads Microsoft’s sign-in components, then opens Microsoft in your browser.")
                    .font(.callout).foregroundStyle(.secondary)
            }

            if let notice = model.notice {
                HStack(spacing: 8) {
                    ProgressView().controlSize(.small)
                    Text(notice).foregroundStyle(.secondary)
                }
            }
            if let error = model.error {
                Label(error, systemImage: "exclamationmark.circle")
                    .fixedSize(horizontal: false, vertical: true)
            }
            if let help = model.calendarHelp {
                switch help {
                case .privacy:
                    Button("Open Calendar Privacy Settings") { model.openCalendarPrivacy() }
                case .localCalendar:
                    Button("Open Apple Calendar") { model.openCalendar() }
                }
            }
            if let requested = model.requestedApproval {
                ApprovalHelp(approval: requested)
            } else if !model.connected {
                ApprovalHelp(approval: .view)
            } else if model.calendar != nil && !model.twoWay {
                ApprovalHelp(approval: .edit)
            }
            ConnectionTestButton(model: model)
            if model.twoWay {
                Text("Testing briefly creates a free appointment with no guests, checks edits in both directions, then removes it.")
                    .font(.callout).foregroundStyle(.secondary)
            }
            if model.pendingProbe != nil && model.notice == nil {
                Text("A temporary test appointment is awaiting cleanup. Sync Now or Test My Connection will retry.")
                    .font(.callout)
            }
        }
        .padding(24)
        .frame(width: 510)
        .fixedSize(horizontal: true, vertical: true)
        .sheet(isPresented: $showMeetings) { MeetingView(model: model) }
        .onAppear {
            if model.takeLaunchTestWindow() { openWindow(id: "connection-test") }
        }
    }
}

private struct ConnectionTestButton: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.openWindow) private var openWindow

    var body: some View {
        Button("Test My Connection") {
            openWindow(id: "connection-test")
            NSApp.activate(ignoringOtherApps: true)
            Task { await model.testConnection() }
        }
        .disabled(model.notice != nil)
    }
}

private struct ConnectionTestView: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.openWindow) private var openWindow
    @Environment(\.dismiss) private var dismiss

    private func symbol(_ state: CheckResult.State) -> (String, Color) {
        switch state {
        case .passed: return ("checkmark.circle.fill", .green)
        case .action: return ("exclamationmark.circle.fill", .orange)
        case .skipped: return ("minus.circle", .secondary)
        default: return ("circle", .secondary)
        }
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 15) {
            Text("Test My Connection").font(.title2.bold())
            if let date = model.lastTestDate, model.notice == nil {
                Text("Last tested \(date.formatted(date: .abbreviated, time: .shortened))")
                    .font(.callout).foregroundStyle(.secondary)
            }
            ForEach(ConnectionStep.allCases) { step in
                let result = model.checks[step] ?? CheckResult(.waiting, "Waiting")
                let (icon, color) = symbol(result.state)
                HStack(alignment: .top, spacing: 10) {
                    Group {
                        if result.state == .running { ProgressView().controlSize(.small) }
                        else { Image(systemName: icon).foregroundStyle(color) }
                    }.frame(width: 18)
                    VStack(alignment: .leading, spacing: 3) {
                        Text(step.rawValue).font(.headline)
                        Text(result.message).foregroundStyle(.secondary).fixedSize(horizontal: false, vertical: true)
                    }
                }
            }
            HStack {
                if model.checks[.calendar]?.state == .action {
                    Button("Calendar Privacy Settings") { model.openCalendarPrivacy() }
                }
                if model.checks.values.contains(where: { $0.state == .action }) {
                    Button("Open Setup") { openWindow(id: "setup"); dismiss() }
                }
                Spacer()
                Button("Run Again") { Task { await model.testConnection() } }.disabled(model.notice != nil)
                Button("Done") { dismiss() }.keyboardShortcut(.cancelAction)
            }
        }
        .padding(22).frame(width: 505).fixedSize(horizontal: true, vertical: true)
    }
}

private struct ApprovalHelp: View {
    let approval: BridgeModel.Approval
    @State private var copied = false

    var body: some View {
        DisclosureGroup("Microsoft asking for admin approval?") {
            VStack(alignment: .leading, spacing: 8) {
                Text("Paste this in Microsoft’s form for Microsoft Graph Command Line Tools, then select Request approval.")
                Text(approval.justification).textSelection(.enabled)
                Button(copied ? "Copied" : "Copy justification") {
                    NSPasteboard.general.clearContents()
                    copied = NSPasteboard.general.setString(approval.justification, forType: .string)
                }
            }
            .font(.callout)
            .padding(.top, 4)
        }
        .onChange(of: approval) { copied = false }
    }
}

private struct BridgeMenu: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.openWindow) private var openWindow

    var body: some View {
        Text(model.notice ?? model.statusTitle)
        if let calendar = model.calendar {
            Text("Last synced \(calendar.lastSync.formatted(date: .abbreviated, time: .shortened))")
        }
        Divider()
        Button("Sync Now") { Task { await model.refresh() } }
            .disabled(model.calendar == nil || model.notice != nil)
        ConnectionTestButton(model: model)
        Button("Open Apple Calendar") { model.openCalendar() }
        Button("Open Outlook Calendar Bridge…") {
            openWindow(id: "setup")
            NSApp.activate(ignoringOtherApps: true)
        }
        Divider()
        Button("Quit Outlook Calendar Bridge") { NSApp.terminate(nil) }
    }
}

private struct MeetingView: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.dismiss) private var dismiss
    @State private var search = ""

    private func openInOutlook(_ link: String?) {
        guard let link, let url = URL(string: link), url.scheme == "https", url.user == nil,
              let host = url.host?.lowercased(),
              ["outlook.office365.com", "outlook.office.com", "outlook.live.com", "outlook.cloud.microsoft"].contains(host) else { return }
        NSWorkspace.shared.open(url)
    }

    private func respond(_ row: OutlookSnapshot.Event, _ action: String) {
        Task { await model.refresh(SyncDecision(uid: row.uid, choice: action, version: row.version ?? "")) }
    }

    private func dateText(_ row: OutlookSnapshot.Event) -> String {
        let format = DateFormatter()
        format.locale = Locale(identifier: "en_US_POSIX")
        format.timeZone = row.allDay ? .current : TimeZone(secondsFromGMT: 0)
        format.dateFormat = row.allDay ? "yyyyMMdd" : "yyyyMMdd'T'HHmmss'Z'"
        guard let date = format.date(from: row.start) else { return row.start }
        return date.formatted(date: .abbreviated, time: row.allDay ? .omitted : .shortened)
    }

    private var visibleMeetings: [OutlookSnapshot.Event] {
        let format = DateFormatter()
        format.locale = Locale(identifier: "en_US_POSIX")
        format.dateFormat = "yyyyMMdd"
        let today = format.string(from: Date())
        return model.meetings.filter {
            search.isEmpty ? String($0.end.prefix(8)) >= today : $0.title.localizedCaseInsensitiveContains(search)
        }
    }

    private func actionLabel(_ name: String) -> String {
        switch name {
        case "sendMac": return "Send Mac Changes to Outlook"
        case "deleteOutlook": return "Confirm Deletion in Outlook"
        default: return "Use Outlook Version"
        }
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 12) {
            HStack {
                Text("Meetings and Invitations").font(.title2.bold())
                Spacer()
                Button("Done") { dismiss() }.keyboardShortcut(.cancelAction)
            }
            if let message = model.notice ?? model.error ?? model.syncMessage {
                Text(message).font(.callout)
            }
            TextField("Find a meeting", text: $search).textFieldStyle(.roundedBorder)
            List {
                if !model.issues.isEmpty {
                    Section("Changes to review") {
                        ForEach(model.issues) { issue in
                            VStack(alignment: .leading, spacing: 5) {
                                Text(issue.title).font(.headline)
                                Text(issue.reason)
                                HStack {
                                    ForEach(issue.options, id: \.self) { action in
                                        Button(actionLabel(action)) {
                                            Task { await model.refresh(.init(uid: issue.uid, choice: action,
                                                                             version: issue.version, stamp: issue.stamp)) }
                                        }
                                    }
                                    if issue.link != nil { Button("Open in Outlook") { openInOutlook(issue.link) } }
                                }
                            }
                            .padding(.vertical, 4)
                        }
                    }
                }
                Section(search.isEmpty ? "Upcoming meetings" : "Search results") {
                    ForEach(visibleMeetings, id: \.uid) { row in
                        VStack(alignment: .leading, spacing: 5) {
                            Text(row.title).font(.headline)
                            Text(dateText(row)).foregroundStyle(.secondary)
                            HStack {
                                if row.kind == "invitation" {
                                    if row.response != "accepted" { Button("Accept") { respond(row, "accept") } }
                                    if row.response != "tentativelyAccepted" { Button("Tentative") { respond(row, "tentativelyAccept") } }
                                    if row.response != "declined" { Button("Decline") { respond(row, "decline") } }
                                }
                                if row.link != nil { Button("Open in Outlook") { openInOutlook(row.link) } }
                            }
                        }
                        .padding(.vertical, 4)
                    }
                }
            }
            .buttonStyle(.bordered)
            .disabled(model.notice != nil)
            Text("Invitation replies go to the organizer. Use Open in Outlook to manage guests and recurring series.")
                .font(.callout).foregroundStyle(.secondary)
        }
        .padding(20)
        .frame(width: 640, height: 500)
    }
}

@MainActor
private final class BridgeAppDelegate: NSObject, NSApplicationDelegate {
    let model = BridgeModel()

    func applicationDidFinishLaunching(_ notification: Notification) {
        Task { await model.start() }
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool {
        false
    }
}

@main
struct OutlookCalendarBridgeApp: App {
    @NSApplicationDelegateAdaptor(BridgeAppDelegate.self) private var delegate

    var body: some Scene {
        Window("Outlook Calendar Bridge", id: "setup") {
            SetupView(model: delegate.model)
        }
        .windowResizability(.contentSize)
        Window("Test My Connection", id: "connection-test") {
            ConnectionTestView(model: delegate.model)
        }
        .windowResizability(.contentSize)
        MenuBarExtra("Outlook Calendar Bridge", systemImage: "calendar.badge.clock") {
            BridgeMenu(model: delegate.model)
        }
    }
}
