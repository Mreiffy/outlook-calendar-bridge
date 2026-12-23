import AppKit
import Foundation
import SwiftUI

private struct BridgeSnapshot: Decodable {
    let account: String?
    let error: String?
    let accountKey: String?
    let twoWay: Bool?
    let busySelection: BusySelection?
    let busyCleanup: Bool?
    let disconnecting: Bool?
    let probe: ConnectionProbe?
}

enum BridgeProcessError: LocalizedError {
    case helperUnavailable
    case adminApprovalRequired
    case signInRequired
    case failed(String)

    var errorDescription: String? {
        switch self {
        case .helperUnavailable:
            return "Download Syncalo again to restore its setup files."
        case .adminApprovalRequired:
            return "Microsoft requires approval from your Microsoft 365 administrator. Use the approval instructions in setup."
        case .signInRequired:
            return "Microsoft needs a new sign-in. Click Reconnect to resume calendar sync."
        case .failed(let message):
            return message
        }
    }
}

struct BridgeProcess {
    let signIn: MicrosoftSignIn

    @MainActor init() { signIn = MicrosoftSignIn() }

    private func lines(_ arguments: [String], authorization: Data?) -> AsyncThrowingStream<String, Error> {
        AsyncThrowingStream { stream in
            let executable = Bundle.main.bundleURL
                .appendingPathComponent("Contents/Helpers/bridge-helper")
            let process = Process()
            let pipe = Pipe()
            process.executableURL = executable
            process.arguments = arguments
            process.standardOutput = pipe
            process.standardError = pipe
            let input = authorization == nil ? nil : Pipe()
            if let input {
                var environment = ProcessInfo.processInfo.environment
                environment["CALENDAR_BRIDGE_AUTH"] = "native"
                process.environment = environment
                process.standardInput = input
            } else {
                process.standardInput = FileHandle.nullDevice
            }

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
                    if let input, let authorization {
                        defer { try? input.fileHandleForWriting.close() }
                        try input.fileHandleForWriting.write(contentsOf: authorization)
                    }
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
                    } else {
                        stream.finish(throwing: Self.failure(for: arguments.first, output: errorOutput))
                    }
                } catch {
                    stream.finish(throwing: error)
                }
            }
        }
    }

    @MainActor func output(_ arguments: [String]) async throws -> String {
        var result: [String] = []
        let authorization = try await signIn.authorize(arguments)
        do {
            for try await line in lines(arguments, authorization: authorization) {
                result.append(line)
            }
            if authorization != nil { try signIn.commit() }
        } catch {
            if authorization != nil { signIn.discard() }
            throw error
        }
        return result.joined(separator: "\n").trimmingCharacters(in: .whitespacesAndNewlines)
    }

    static func failure(for operation: String?, output: String) -> BridgeProcessError {
        let message = output.lowercased()
        if message.contains("aadsts90094") || message.contains("admin_consent_required") || message.contains("admin approval") {
            return .adminApprovalRequired
        }
        if message.contains("aadsts53003") {
            return .failed("Your organization blocked sign-in to \(MicrosoftApp.name). Contact your Microsoft 365 administrator.")
        }
        if ["refresh", "sync-two-way", "sync-busy", "preview-busy"].contains(operation ?? "") {
            if message.contains("timed out") {
                return .failed("Outlook did not respond in time. Syncalo will retry automatically.")
            }
            if ["interaction_required", "login_required", "invalid_grant", "aadsts50058", "aadsts50076",
                "aadsts50079", "aadsts50173", "aadsts70043", "aadsts700082"].contains(where: message.contains) {
                return .signInRequired
            }
        }
        if message.contains("aadsts65001") || message.contains("consent_required") {
            return .failed("Microsoft needs your consent. Sign in again with your work account. If Microsoft shows Approval required, use the approval instructions below.")
        }
        return .failed(failureMessage(for: operation, message: message))
    }

    private static func failureMessage(for operation: String?, message: String) -> String {
        if message.contains("saved sync records could not be read") {
            return "Syncalo couldn’t read its saved records on this Mac. Restore ~/Library/Application Support/\(SupportFolder.name)/state from a backup, then try again."
        }
        if operation == "preview-busy" {
            return "Outlook could not prepare the preview. Check your connection and try again."
        }
        if ["reset-sync", "stop-editing", "prepare-disconnect", "disconnect", "forget-local"].contains(operation ?? "") {
            if message.contains("finish the connection test") { return "Run Test My Connection to finish cleanup first." }
            if message.contains("appointments still need confirmation") { return "Sync Now to confirm your new appointments first." }
            return "Account cleanup is incomplete. Check your calendar connection and try again."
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
        if message.contains("timed out") {
            return "Outlook took too long to respond. Syncalo will retry automatically."
        }
        if operation == "set-busy-sources" {
            return "Microsoft could not confirm calendar write access. Check your sign-in and choose Save again."
        }
        if operation == "sync-busy" {
            return "Outlook could not verify your Busy blocks. Check your connection and choose Sync Now."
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
    enum Approval: String, Codable {
        case view, edit, availability

        var justification: String {
            switch self {
            case .view: return "Please approve delegated Calendars.ReadBasic so I can view my work Outlook calendar in Apple Calendar on my Mac."
            case .edit: return "Please approve delegated Calendars.ReadWrite so I can sync work events between Outlook and Apple Calendar and respond to meeting invitations from my Mac."
            case .availability: return "Please approve delegated Calendars.ReadWrite so I can show personal appointments as private Busy time in my work calendar and avoid double booking."
            }
        }
    }

    private struct ApprovalReminder: Codable {
        let email: String
        let scope: Approval

        func matches(_ address: String) -> Bool {
            email.caseInsensitiveCompare(address.trimmingCharacters(in: .whitespacesAndNewlines)) == .orderedSame
        }
    }

    @Published var email = ""
    @Published var notice: String?
    @Published var error: String?
    @Published private(set) var connected = false
    @Published private(set) var disconnecting = false
    @Published private(set) var accountMessage: String?
    @Published private(set) var twoWay = false
    @Published private(set) var twoWayError: String?
    @Published private(set) var busySelection = BusySelection()
    @Published private(set) var busyStatus: BusyStatus?
    @Published private(set) var busyError: String?
    private var busyCleanup = false
    @Published private(set) var preview: (selection: BusySelection, result: BusyPreview)?
    @Published private(set) var previewError: String?
    @Published private(set) var overlaps: [WorkOverlap] = []
    @Published private(set) var stopped = false
    private var awakeSince = Date()
    private let busySuccessKey = "lastBusySuccess"
    @Published private(set) var phone: PhoneCalendarState?
    @Published private(set) var phoneError: String?
    @Published private(set) var issues: [SyncIssue] = []
    @Published private(set) var meetings: [OutlookSnapshot.Event] = []
    @Published private(set) var syncMessage: String?
    private var accountKey = ""
    private var waitingForSignIn = false
    @Published private(set) var calendar: CalendarMirrorSummary?
    let login = LoginItem()
    let alerts = SyncAlerts()
    @Published var closeSetupAfterLogin = false
    @Published private(set) var calendarHelp: CalendarHelp?
    @Published private(set) var requestedApproval: Approval?
    @Published private var approvalReminder: ApprovalReminder?
    @Published private(set) var checks: [ConnectionStep: CheckResult] = [:]
    @Published private(set) var pendingProbe: ConnectionProbe?
    @Published private(set) var lastTestDate: Date?
    private var launchTestWindow = ProcessInfo.processInfo.arguments.contains("--test-connection")
    private let approvalKey = "microsoftCalendarApproval"
    let runningFromInstaller: Bool
    /// Two apps writing the same calendar could duplicate its events. Syncalo waits for Calendar Bridge to quit.
    @Published private(set) var previousRunning = false
    private var resuming = false

    init() {
        let bundle = Bundle.main.bundleURL
        let readOnly = try? bundle.resourceValues(forKeys: [.volumeIsReadOnlyKey]).volumeIsReadOnly
        runningFromInstaller = Self.isInstallerLocation(bundle, readOnly: readOnly)
        guard !runningFromInstaller else { return }
        previousRunning = !PreviousInstall.copies.isEmpty
        if !previousRunning { loadSettings() }
    }

    private func loadSettings() {
        PreviousInstall.carryOver()
        alerts.reload()
        lastTestDate = UserDefaults.standard.dictionary(forKey: "lastConnectionTest")?["date"] as? Date
        if let data = UserDefaults.standard.data(forKey: approvalKey),
           let saved = try? JSONDecoder().decode(ApprovalReminder.self, from: data) {
            approvalReminder = saved
            email = saved.email
        }
        do { phone = try mirror.phoneState() }
        catch { phoneError = "The iPhone calendar settings could not be read on this Mac." }
        if phoneError == nil { phoneError = UserDefaults.standard.string(forKey: "lastPhoneSyncError") }
    }

    func previousLaunched() {
        guard !runningFromInstaller, !PreviousInstall.copies.isEmpty else { return }
        previousRunning = true
    }

    /// Runs when Calendar Bridge quits, whether Syncalo asked it to or the user did.
    func previousQuit() async {
        guard previousRunning, !resuming, PreviousInstall.copies.isEmpty else { return }
        guard refreshLoop != nil else {
            previousRunning = false
            loadSettings()
            await start(atLogin: false)
            return
        }
        resuming = true
        defer { resuming = false }
        // Let work that began before Calendar Bridge opened finish first.
        while notice != nil { try? await Task.sleep(for: .milliseconds(250)) }
        // The account, its calendars and every choice may have changed there.
        clearAccount()
        loadSettings()
        do {
            try await loadAccount()
            if connected { calendar = mirror.summary }
            else {
                // Disconnected there. Finish the same cleanup here.
                mirror.forgetBinding()
                try? process.signIn.forget()
            }
        } catch { report(error) }
        guard PreviousInstall.copies.isEmpty else { return }
        previousRunning = false
        if connected && mirror.hasAccess { await refresh() }
    }

    func replacePrevious() async -> Bool {
        guard await PreviousInstall.quit() else { return false }
        Task { await previousQuit() }
        return true
    }

    static func isInstallerLocation(_ bundle: URL, readOnly: Bool?) -> Bool {
        bundle.pathComponents.contains("AppTranslocation") || (bundle.path.hasPrefix("/Volumes/") && readOnly != false)
    }

    var requiredApproval: Approval? {
        guard let saved = approvalReminder, saved.matches(email) else { return nil }
        return saved.scope
    }

    var needsReconnect: Bool {
        connected && (waitingForSignIn || requiredApproval == (twoWay ? .edit : .view))
    }

    var approvalHelp: Approval? {
        if let requestedApproval { return requestedApproval }
        if let requiredApproval { return requiredApproval }
        if !connected { return .view }
        return calendar != nil && !twoWay ? .edit : nil
    }

    func retryButton(for approval: Approval) -> String {
        if approval == .availability { return "Save in Outlook Availability…" }
        guard connected else { return "Connect Outlook" }
        if approval == .edit && !twoWay { return calendar == nil ? "Enable Calendar Sync" : "Enable Two-Way Sync" }
        return "Reconnect…"
    }

    func takeLaunchTestWindow() -> Bool {
        defer { launchTestWindow = false }
        return launchTestWindow
    }

    var statusTitle: String {
        if previousRunning { return "Calendar Bridge is still running" }
        if disconnecting { return "Finishing disconnect" }
        if error != nil { return "Sync needs attention" }
        if requiredApproval == .view || (requiredApproval == .edit && twoWay) { return "Microsoft needs admin approval" }
        if !issues.isEmpty { return "Calendar changes need review" }
        if stopped { return "Sync has stopped" }
        if busyNeedsAttention { return "Outlook availability needs attention" }
        if phoneError != nil { return "iPhone calendar needs attention" }
        if connected && calendar == nil { return "Finish Apple Calendar setup" }
        if !twoWay && busySelection.mode != .off { return "Outlook availability is on" }
        if calendar != nil { return twoWay ? "Two-way sync is on" : "View-only sync is on" }
        return "Connect your Outlook calendar"
    }

    var checkTitle: String {
        if checks.values.contains(where: { $0.state == .running }) { return "Testing your connection…" }
        if checks.values.contains(where: { $0.state == .action }) { return "Your connection needs attention" }
        guard checks[.microsoft]?.state == .passed, checks[.calendar]?.state == .passed,
              checks[.incoming]?.state == .passed else { return "Test My Connection" }
        if checks[.outgoing]?.state == .passed && checks[.cleanup]?.state == .passed { return "Two-way sync is working" }
        if checks[.outgoing]?.state == .skipped && checks[.cleanup]?.state == .skipped { return "Outlook to Apple Calendar is working" }
        if busySelection.mode != .off && checks[.outgoing]?.state == .passed { return "Outlook availability is working" }
        return "Test My Connection"
    }

    private let process = BridgeProcess()
    let updates = UpdateService()
    private let mirror = CalendarMirror()
    private var refreshLoop: Task<Void, Never>?
    private var lastRefreshAttempt = Date.distantPast
    private var phoneSetupLoop: Task<Void, Never>?
    private let legacyKey = "retiredLocalSubscription"

    private var lostCalendarAccess: Bool { connected && mirror.binding != nil && !mirror.hasAccess }

    /// Drives the menu bar icon. A single missed refresh retries by itself and stays quiet.
    var needsAttention: Bool {
        previousRunning || connected && !disconnecting && (stopped || needsReconnect || !issues.isEmpty || busyStatus?.needsAttention == true)
    }

    var stoppedReason: String {
        if needsReconnect { return "Microsoft needs you to sign in again. New meetings and personal time aren’t syncing." }
        if lostCalendarAccess { return "Syncalo lost access to Apple Calendar. Allow Full Access in System Settings → Privacy & Security → Calendars." }
        return "Your calendars haven’t synced for a while. Open Syncalo to check the connection."
    }

    private func checkHealth() {
        guard connected, !disconnecting, !previousRunning, mirror.binding != nil else { stopped = false; return }
        var successes = [mirror.binding?.lastSync]
        if busySelection.mode != .off { successes.append(UserDefaults.standard.object(forKey: busySuccessKey) as? Date) }
        let health = SyncHealth(lastSuccess: successes.contains(where: { $0 == nil }) ? nil : successes.compactMap { $0 }.min(),
                                awakeSince: awakeSince, needsUser: needsReconnect || lostCalendarAccess,
                                lastAlert: alerts.lastAlert)
        let now = health.stopped(at: Date())
        if stopped && !now { alerts.resolved() }
        if stopped != now { stopped = now }
        alerts.report(health, reason: stoppedReason)
    }

    func woke() async {
        awakeSince = Date()
        await refreshIfDue()
        checkHealth()
    }

    var busyNeedsAttention: Bool { busyError != nil || busyStatus?.needsAttention == true }

    var busySummary: String? {
        if busyNeedsAttention { return "Needs attention" }
        guard busySelection.mode != .off || busyCleanup else { return nil }
        return busyStatus?.summary ?? "Checking…"
    }

    var overlapSummary: String {
        overlaps.count == 1 ? "1 meeting over personal time" : "\(overlaps.count) meetings over personal time"
    }

    private var verifyingBusyChanges: Bool {
        !busyNeedsAttention && busyStatus?.complete == false
    }

    func start(atLogin: Bool) async {
        guard !runningFromInstaller, !previousRunning, refreshLoop == nil else { return }
        updates.start()
        alerts.start()
        refreshLoop = Task { [weak self] in
            var delay: TimeInterval = 60
            while !Task.isCancelled {
                do { try await Task.sleep(for: .seconds(delay)) } catch { return }
                guard let self else { return }
                guard !self.previousRunning else { continue }
                let started = Date()
                if self.verifyingBusyChanges && Date().timeIntervalSince(self.lastRefreshAttempt) < 60 {
                    if self.notice == nil {
                        await self.updateBusy()
                        self.notice = nil
                    }
                } else { await self.refreshIfDue() }
                // Permission can change in System Settings at any time.
                await self.alerts.refresh()
                self.checkHealth()
                // Count network time toward the interval, with a pause after slow requests.
                delay = self.verifyingBusyChanges ? 10 : max(10, 60 - Date().timeIntervalSince(started))
            }
        }
        let arguments = ProcessInfo.processInfo.arguments
        let runTest = arguments.contains("--test-connection")
        let finishSetup = arguments.contains("--finish-setup")
        if runTest && !finishSetup {
            await testConnection()
            return
        }
        do {
            try await loadAccount()
            calendar = mirror.summary
            if connected && !disconnecting && arguments.contains("--enable-open-at-login") {
                await login.setEnabled(true)
            }
            if atLogin && connected && !disconnecting && mirror.hasAccess && calendar != nil && !runTest && !finishSetup {
                closeSetupAfterLogin = true
            }
            if connected && !mirror.hasAccess && (twoWay || finishSetup || mirror.awaitingPermissionForLinkedCalendar) {
                notice = "Choose Allow Full Access in the macOS Calendar prompt…"
                defer { notice = nil }
                try await mirror.requestAccess()
            }
            if disconnecting { await disconnect(); return }
            if !runTest && connected && mirror.hasAccess { await refresh() }
        } catch {
            report(error)
        }
        if runTest { await testConnection() }
        if arguments.contains("--enable-iphone-busy"), connected {
            updatePhone(choosing: .busy)
        }
        if arguments.contains("--enable-busy-all"), connected {
            var selection = busySelection
            selection.mode = .all
            selection.calendars = []
            await setBusy(selection)
        }
    }

    func connect() async {
        guard notice == nil else { return }
        error = nil
        if runningFromInstaller {
            error = "Move Syncalo into Applications, then open it again."
            return
        }
        let address = email.trimmingCharacters(in: .whitespacesAndNewlines)
        guard address.range(of: #"^[^@\s]+@[^@\s]+\.[^@\s]+$"#, options: .regularExpression) != nil else {
            error = "Enter your primary Outlook work email address."
            return
        }
        notice = "Preparing Microsoft sign-in components…"
        defer {
            notice = nil
            requestedApproval = nil
        }
        do {
            if !MicrosoftApp.registered { _ = try await process.output(["install"]) }
            requestedApproval = twoWay ? .edit : .view
            notice = "Finish signing in to \(MicrosoftApp.name) in your browser…"
            accountMessage = nil
            _ = try await process.output(["connect", "--account", address])
            authorized(twoWay ? .edit : .view)
            requestedApproval = nil
            try await loadAccount()
            if disconnecting { return }
            notice = "Waiting for Calendar access…"
            try await mirror.requestAccess()
            if twoWay { try await syncCalendar() } else { try await applyCalendar() }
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
        } catch {
            report(error)
        }
    }

    func enableTwoWay() async {
        guard notice == nil else { return }
        error = nil
        twoWayError = nil
        requestedApproval = .edit
        notice = "Allow \(MicrosoftApp.name) to edit your Outlook calendar…"
        defer {
            notice = nil
            requestedApproval = nil
        }
        do {
            _ = try await process.output(["enable-two-way"])
            authorized(.edit)
            requestedApproval = nil
            try await loadAccount()
            notice = "Waiting for Calendar access…"
            try await mirror.requestAccess()
            try await syncCalendar()
        } catch {
            report(error)
        }
    }

    func refreshIfDue() async {
        guard !previousRunning else { return }
        if disconnecting {
            if notice == nil && error == nil && !busyNeedsAttention { await disconnect() }
            return
        }
        guard connected, notice == nil, !waitingForSignIn,
              Date().timeIntervalSince(lastRefreshAttempt) >= 30 else { return }
        if mirror.binding != nil && mirror.hasAccess {
            await refresh()
        } else if busySelection.mode == .off && busyCleanup {
            // Turning availability off needs only the Outlook receipts, even if Calendar access was revoked.
            lastRefreshAttempt = Date()
            defer { notice = nil }
            await updateBusy()
        }
    }

    func refresh(_ decision: SyncDecision? = nil) async {
        guard !previousRunning else { return }
        if disconnecting { await disconnect(); return }
        guard notice == nil else { return }
        lastRefreshAttempt = Date()
        if phone?.mode == .off && phone?.needsUpdate == true { updatePhone() }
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

    func busyChoices() throws -> [BusyCalendarChoice] { try mirror.availabilityChoices() }

    func setBusy(_ selection: BusySelection) async {
        guard connected, notice == nil else { return }
        busyError = nil
        requestedApproval = .availability
        notice = selection.mode == .off ? "Turning off Outlook availability…" : "Checking Microsoft calendar write access…"
        defer { notice = nil; requestedApproval = nil }
        do {
            if selection.mode != .off { try await mirror.requestAccess() }
            _ = try await process.output(selection.saveArguments(owner: accountKey))
            if selection.mode != .off { authorized(.availability) }
            if selection.mode == .off && requiredApproval == .availability { clearApproval() }
            try await loadAccount()
            busyStatus = nil
            preview = nil
            if selection.mode == .off { overlaps = [] }
            // A fresh start. An old success from before availability was turned off is not a stall.
            else { UserDefaults.standard.set(Date(), forKey: busySuccessKey) }
            await updateBusy()
        } catch {
            busyError = error.localizedDescription
            if let failure = error as? BridgeProcessError, case .adminApprovalRequired = failure { report(failure) }
        }
    }

    func clearPreview() {
        preview = nil
        previewError = nil
    }

    /// Compare a selection with Outlook before anything is saved or written.
    func previewBusy(_ selection: BusySelection) async {
        guard connected, notice == nil, selection.mode != .off else { return }
        clearPreview()
        notice = "Comparing your calendars…"
        defer { notice = nil }
        do {
            try await mirror.requestAccess()
            let ticket = UUID()
            let file = try mirror.captureAvailability(account: accountKey, selection: selection, ticket: ticket)
            defer { try? FileManager.default.removeItem(at: file) }
            let json = try await process.output(["preview-busy", "--ticket", ticket.uuidString.lowercased()])
            preview = (selection, try JSONDecoder().decode(BusyPreview.self, from: Data(json.utf8)))
        } catch { previewError = error.localizedDescription }
    }

    /// Manage Busy blocks left by a Mac or an installation that no longer runs.
    func takeOverBusyBlocks() async {
        guard connected, notice == nil, !disconnecting, busySelection.mode != .off else { return }
        defer { notice = nil }
        await updateBusy(takeOver: true)
    }

    @discardableResult
    private func updateBusy(refreshMirror: Bool = false, takeOver: Bool = false) async -> Bool {
        guard busySelection.mode != .off || busyCleanup else { return false }
        do {
            let ticket = UUID()
            let file = try mirror.captureAvailability(account: accountKey, selection: busySelection, ticket: ticket)
            defer { try? FileManager.default.removeItem(at: file) }
            notice = refreshMirror ? "Syncing Outlook and private Busy time…" : "Updating private Busy time in Outlook…"
            var args = ["sync-busy", "--ticket", ticket.uuidString.lowercased()]
            if refreshMirror { args.append("--refresh") }
            if takeOver { args.append("--adopt") }
            let json = try await process.output(args)
            let result = try JSONDecoder().decode(BusyStatus.self, from: Data(json.utf8))
            busyStatus = result
            if result.accepted { UserDefaults.standard.set(Date(), forKey: busySuccessKey) }
            overlaps = mirror.describe(result.overlaps ?? [])
            busyCleanup = busySelection.mode != .off || !result.complete
            busyError = nil
            return result.refreshed == true
        } catch {
            busyError = error.localizedDescription
            return false
        }
    }

    func updatePhone(choosing mode: PhoneMode? = nil, action: PhoneAction = .check) {
        do {
            phone = try mirror.syncPhone(account: accountKey, choosing: mode, action: action)
            phoneError = nil
            UserDefaults.standard.removeObject(forKey: "lastPhoneSyncError")
        } catch {
            phone = try? mirror.phoneState()
            phoneError = (error as? ConnectionCheckError)?.message ?? (error as? CalendarMirrorError)?.errorDescription
                ?? "Apple Calendar could not update the iCloud copy. Check iCloud Calendar on this Mac, then try again."
            UserDefaults.standard.set(phoneError, forKey: "lastPhoneSyncError")
        }
        if phone?.awaitingDevice != true {
            phoneSetupLoop?.cancel()
            phoneSetupLoop = nil
        } else if phoneSetupLoop == nil {
            phoneSetupLoop = Task { [weak self] in
                while !Task.isCancelled {
                    do { try await Task.sleep(for: .seconds(15)) } catch { return }
                    guard let self else { return }
                    if self.connected && !self.disconnecting && !self.previousRunning && self.notice == nil && self.mirror.hasAccess { self.updatePhone() }
                }
            }
        }
    }

    func openCalendarPrivacy() {
        if let url = URL(string: "x-apple.systempreferences:com.apple.preference.security?Privacy_Calendars") {
            NSWorkspace.shared.open(url)
        }
    }

    private func loadAccount() async throws {
        let json = try await process.output(["status"])
        let state = try JSONDecoder().decode(BridgeSnapshot.self, from: Data(json.utf8))
        pendingProbe = state.probe
        if let account = state.account {
            email = account
            if let saved = approvalReminder, !saved.matches(account) { clearApproval() }
            accountKey = state.accountKey ?? ""
            twoWay = state.twoWay == true
            disconnecting = state.disconnecting == true
            busySelection = state.busySelection ?? BusySelection()
            busyCleanup = state.busyCleanup == true
            process.signIn.email = account
            process.signIn.editing = twoWay
            process.signIn.availability = busyCleanup || busySelection.mode != .off
            connected = true
        } else if state.error != nil && requiredApproval == nil {
            error = "Outlook is waiting to connect. Sign in to try again."
        }
    }

    private func syncCalendar(_ decision: SyncDecision? = nil) async throws {
        guard !disconnecting else { return }
        let refreshed = await updateBusy(refreshMirror: !twoWay)
        if let probe = pendingProbe { try? await cleanProbe(probe) }
        if twoWay {
            notice = "Syncing Apple Calendar and Outlook…"
            let capture = try mirror.capture(account: accountKey, decision: decision)
            _ = try await process.output(["sync-two-way"])
            authorized(.edit)
            let result = try mirror.finish(capture)
            calendar = result.summary
            meetings = result.meetings
            issues = result.issues
            syncMessage = result.message
            waitingForSignIn = false
            calendarHelp = nil
            UserDefaults.standard.removeObject(forKey: "lastSyncError")
            updatePhone()
            // The two-way read is newer than the availability read. Use its meeting names.
            if busyError == nil { overlaps = mirror.describe(busyStatus?.overlaps ?? []) }
            finishedSync()
            return
        }
        if !refreshed {
            notice = "Refreshing Outlook…"
            _ = try await process.output(["refresh"])
        }
        authorized(.view)
        try await applyCalendar()
        finishedSync()
    }

    private func finishedSync() {
        checkHealth()
        if busySelection.mode != .off && busyError == nil && busyStatus != nil { alerts.report(overlaps) }
    }

    private func authorized(_ scope: Approval) {
        if scope == .edit || !twoWay { waitingForSignIn = false }
        guard let requiredApproval, requiredApproval == .view || requiredApproval == scope || scope == .edit else { return }
        clearApproval()
    }

    private func clearApproval() {
        approvalReminder = nil
        UserDefaults.standard.removeObject(forKey: approvalKey)
    }

    private func applyCalendar() async throws {
        notice = "Updating Apple Calendar…"
        calendar = try mirror.applySnapshot()
        updatePhone()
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
        if let failure = error as? BridgeProcessError, case .adminApprovalRequired = failure, !email.isEmpty {
            let scope = requestedApproval ?? (twoWay ? .edit : .view)
            let reminder = ApprovalReminder(email: email.trimmingCharacters(in: .whitespacesAndNewlines), scope: scope)
            if let encoded = try? JSONEncoder().encode(reminder) { UserDefaults.standard.set(encoded, forKey: approvalKey) }
            approvalReminder = reminder
            waitingForSignIn = connected && scope == (twoWay ? .edit : .view)
            self.error = nil
            return
        }
        if requestedApproval == .edit && connected && !twoWay && calendar != nil {
            twoWayError = error.localizedDescription
            return
        }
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
        var diagnostic = ["phase": notice ?? "Starting", "domain": nsError.domain,
                          "code": String(nsError.code)]
        if error is CalendarMirrorError || error is BridgeProcessError {
            diagnostic["message"] = error.localizedDescription
        }
        UserDefaults.standard.set(diagnostic, forKey: "lastSyncError")
    }

    func resetSync(stopEditing: Bool = false) async {
        guard connected, notice == nil, !disconnecting else { return }
        accountMessage = nil
        error = nil
        notice = "Checking the connection…"
        defer { notice = nil }
        do {
            if stopEditing {
                guard issues.isEmpty, pendingProbe == nil else {
                    throw ConnectionCheckError("Resolve pending changes and finish connection testing first.")
                }
                _ = try await process.output(["stop-editing", "--owner", accountKey])
                try await loadAccount()
                issues = []
                meetings = []
                syncMessage = nil
            } else {
                _ = try await process.output(["reset-sync", "--owner", accountKey])
            }
            if !twoWay {
                try await syncCalendar()
                accountMessage = stopEditing ? "Two-way editing is off." : "Calendar refreshed from Outlook."
            } else {
                accountMessage = "Refresh history reset. Your saved edits will be checked on the next sync."
            }
        } catch { report(error) }
    }

    func disconnect(localOnly: Bool = false) async {
        guard connected, notice == nil, !login.changing else { return }
        error = nil
        accountMessage = nil
        notice = "Preparing to disconnect…"
        defer { notice = nil }
        do {
            var kept = 0
            if !localOnly {
                if !disconnecting {
                    guard issues.isEmpty && pendingProbe == nil else {
                        throw ConnectionCheckError("Resolve pending changes and finish connection testing first.")
                    }
                    _ = try await process.output(["prepare-disconnect", "--owner", accountKey])
                    disconnecting = true
                    try await loadAccount()
                }
                if busyCleanup {
                    await updateBusy()
                    if busyCleanup {
                        accountMessage = busyError ?? busyStatus?.message ?? "Removing private Busy blocks…"
                        return
                    }
                }
                notice = "Removing calendar copies…"
                if let state = try mirror.phoneState() {
                    guard state.account == accountKey else { throw ConnectionCheckError("Check your previous iPhone calendar first.") }
                    phone = try mirror.syncPhone(account: accountKey, choosing: .off)
                    if phone?.previous?.isEmpty == false {
                        phone = try mirror.syncPhone(account: accountKey, action: .removePrevious)
                    }
                }
                kept = try mirror.removeLinkedCopies(account: accountKey)
            }
            try process.signIn.forget()
            _ = try await process.output([localOnly ? "forget-local" : "disconnect", "--owner", accountKey])
            mirror.forgetBinding()
            phoneSetupLoop?.cancel()
            phoneSetupLoop = nil
            await login.setEnabled(false)
            clearApproval()
            for key in ["lastSyncError", "lastPhoneSyncError", "lastConnectionTest", "outlookConnectionTestEvent",
                        busySuccessKey] {
                UserDefaults.standard.removeObject(forKey: key)
            }
            clearAccount()
            alerts.forget()
            accountMessage = localOnly ? "Account forgotten. Calendar events were left in place." :
                (kept == 0 ? "Disconnected. You can connect another account." :
                 "Disconnected. \(kept) changed or unverified copies were left on this Mac.")
            if login.enabled {
                accountMessage = (accountMessage ?? "") + " Remove Syncalo from Login Items in System Settings."
            }
        } catch { report(error) }
    }

    private func clearAccount() {
        connected = false
        email = ""
        accountKey = ""
        disconnecting = false
        busySelection = BusySelection()
        busyStatus = nil
        busyCleanup = false
        busyError = nil
        clearPreview()
        overlaps = []
        stopped = false
        phone = nil
        phoneError = nil
        checks = [:]
        lastTestDate = nil
        pendingProbe = nil
        calendar = nil
        calendarHelp = nil
        twoWay = false
        twoWayError = nil
        syncMessage = nil
        waitingForSignIn = false
        meetings = []
        issues = []
        error = nil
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
        guard notice == nil, !disconnecting else { return }
        notice = "Testing your calendar connection…"
        checks = [:]
        defer {
            notice = nil
            for step in ConnectionStep.allCases where checks[step] == nil {
                checks[step] = CheckResult(.skipped, "Complete the checks above to run this step.")
            }
            let completed = Date()
            let states = Dictionary(uniqueKeysWithValues: checks.map { ($0.key.rawValue, $0.value.state.rawValue) })
            login.refresh()
            UserDefaults.standard.set(["date": completed, "checks": states, "openAtLogin": login.diagnostic],
                                      forKey: "lastConnectionTest")
            lastTestDate = completed
        }
        let access = mirror.hasAccess
        checks[.calendar] = access ? .init(.passed, "Full Calendar access is on.")
            : .init(.action, "Allow full Calendar access for Syncalo, then run the test again.")
        checks[.microsoft] = .init(.running, "Reading your primary calendar from Microsoft…")
        var checkedAvailability = false
        do {
            try await loadAccount()
            guard !disconnecting else { throw ConnectionCheckError("Finish disconnecting in Account settings.") }
            calendar = mirror.summary
            guard connected else { throw ConnectionCheckError("Open setup and choose Connect Outlook to sign in.") }
            lastRefreshAttempt = Date()
            checkedAvailability = access && !twoWay && pendingProbe == nil && (busySelection.mode != .off || busyCleanup)
            var refreshed = false
            if checkedAvailability { refreshed = await updateBusy(refreshMirror: true) }
            if !refreshed { _ = try await process.output(["refresh"]) }
            authorized(twoWay ? .edit : .view)
            checks[.microsoft] = .init(.passed, "Microsoft confirmed access to your primary calendar.")
        } catch {
            if let failure = error as? BridgeProcessError, case .adminApprovalRequired = failure { report(failure) }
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
            checks[.outgoing] = .init(.skipped, "Calendar editing is off.")
            checks[.cleanup] = .init(.skipped, "This check uses your existing calendar events.")
            if checkedAvailability || busySelection.mode != .off || busyCleanup {
                if !checkedAvailability { await updateBusy() }
                if let busyError { checks[.outgoing] = .init(.action, busyError) }
                else if let status = busyStatus {
                    checks[.outgoing] = .init(status.complete ? .passed : .action, status.message)
                }
            }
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
    @Environment(\.dismiss) private var dismiss
    @State private var showMeetings = false
    @State private var showAccount = false
    @State private var showAbout = false
    @State private var showOverlaps = false
    @State private var showPhone = ProcessInfo.processInfo.arguments.contains("--show-iphone-setup")
    @State private var showAvailability = ProcessInfo.processInfo.arguments.contains("--show-availability")
    @Environment(\.openWindow) private var openWindow

    var body: some View {
        VStack(alignment: .leading, spacing: 15) {
            HStack(spacing: 13) {
                Image(systemName: "calendar.badge.clock")
                    .font(.system(size: 30, weight: .medium))
                    .foregroundStyle(Color.accentColor)
                    .accessibilityHidden(true)
                VStack(alignment: .leading, spacing: 4) {
                    Text(model.statusTitle)
                        .font(.title2.weight(.semibold))
                    if model.connected {
                        Text(verbatim: model.email).textSelection(.enabled).foregroundStyle(.secondary)
                    } else {
                        Text("View your work calendar in Apple Calendar on this Mac.")
                            .fixedSize(horizontal: false, vertical: true)
                    }
                }
            }

            if model.disconnecting {
                Text(model.accountMessage ?? "Syncalo is removing upcoming Busy blocks and calendar copies. You can leave this window open or return later.")
                    .fixedSize(horizontal: false, vertical: true)
                if let notice = model.notice { ProgressView(notice).controlSize(.small) }
                HStack {
                    Button("Continue Disconnect") { Task { await model.disconnect() } }
                    Button("Reconnect…") { Task { await model.connect() } }
                    Button("Account…") { showAccount = true }
                }.disabled(model.notice != nil)
            } else if model.connected {
                if let calendar = model.calendar {
                    VStack(alignment: .leading, spacing: 4) {
                        Text("Outlook (On My Mac)").font(.headline)
                        HStack(spacing: 6) {
                            if let notice = model.notice {
                                ProgressView().controlSize(.small)
                                Text(notice)
                            } else {
                                Text("\(calendar.count) events · Last synced \(calendar.lastSync.formatted(date: .abbreviated, time: .shortened))")
                            }
                        }
                        .font(.callout).foregroundStyle(.secondary)
                    }
                    HStack {
                        Button("Open Apple Calendar") { model.openCalendar() }.buttonStyle(.borderedProminent)
                        Group {
                            Button("Sync Now") { Task { await model.refresh() } }
                            if model.error != nil || model.needsReconnect {
                                Button("Reconnect…") { Task { await model.connect() } }
                            }
                        }
                        .disabled(model.notice != nil)
                    }
                    if model.twoWay {
                        Button(model.issues.isEmpty ? "Meetings and Invitations…" : "Review Changes (\(model.issues.count))…") {
                            showMeetings = true
                        }
                        if let message = model.syncMessage {
                            Text(message).font(.callout).foregroundStyle(.secondary)
                        }
                    }
                } else if model.needsReconnect {
                    Button("Reconnect…") { Task { await model.connect() } }
                        .buttonStyle(.borderedProminent)
                        .disabled(model.notice != nil)
                } else {
                    Text("Choose Allow Full Access when macOS asks. Syncalo uses it to update its own On My Mac calendar.")
                        .fixedSize(horizontal: false, vertical: true)
                    Button("Enable Calendar Sync") { Task { await model.enableCalendar() } }
                        .buttonStyle(.borderedProminent)
                        .disabled(model.notice != nil)
                }
            } else {
                if let message = model.accountMessage { Text(message).font(.callout) }
                VStack(alignment: .leading, spacing: 6) {
                    Text("Primary Outlook work email")
                        .font(.callout.weight(.medium))
                    TextField(text: $model.email, prompt: Text(verbatim: "you@example.com")) {
                        Text("Primary Outlook work email")
                    }
                        .textFieldStyle(.roundedBorder)
                        .textContentType(.emailAddress)
                        .accessibilityLabel("Primary Outlook work email")
                        .disabled(model.notice != nil)
                }
                Button("Connect Outlook") { Task { await model.connect() } }
                    .buttonStyle(.borderedProminent)
                    .keyboardShortcut(.defaultAction)
                    .disabled(model.notice != nil || model.email.trimmingCharacters(in: .whitespacesAndNewlines).isEmpty)
                if MicrosoftApp.registered {
                    Text("Choose the same account in the Microsoft sign-in window. Viewing events starts with read-only access.").font(.callout)
                } else {
                    Text("Sign in with the same account in your browser. Microsoft lists the app as **Microsoft Graph Command Line Tools**, published by **Microsoft Corporation**.")
                        .font(.callout).fixedSize(horizontal: false, vertical: true)
                }
            }

            if model.calendar == nil, !model.disconnecting, let notice = model.notice {
                HStack(spacing: 8) {
                    ProgressView().controlSize(.small)
                    Text(notice).foregroundStyle(.secondary)
                }
            }
            if let error = model.error {
                Label(error, systemImage: "exclamationmark.circle")
                    .fixedSize(horizontal: false, vertical: true)
            } else if model.stopped && !model.disconnecting {
                Label(model.stoppedReason, systemImage: "exclamationmark.circle")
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
            if !model.disconnecting && (model.calendar != nil || model.phone != nil || model.phoneError != nil || model.busySummary != nil) {
                Divider()
                if model.calendar != nil || model.busySummary != nil {
                    HStack {
                        Button { showAvailability = true } label: { Label("Outlook Availability…", systemImage: "calendar.badge.clock") }
                        Spacer()
                        if model.busyNeedsAttention {
                            Label("Needs attention", systemImage: "exclamationmark.circle").font(.callout)
                        } else if let summary = model.busySummary {
                            Text("\(model.busySelection.mode.label) · \(summary)").font(.callout).foregroundStyle(.secondary)
                        } else {
                            Text("Off").font(.callout).foregroundStyle(.secondary)
                        }
                    }
                }
                if !model.overlaps.isEmpty {
                    HStack {
                        Button { showOverlaps = true } label: {
                            Label("Review Overlaps…", systemImage: "calendar.badge.exclamationmark")
                        }
                        Spacer()
                        Text(model.overlapSummary).font(.callout)
                    }
                }
                HStack {
                    Button { showPhone = true } label: { Label("iPhone Calendar…", systemImage: "iphone") }
                    Spacer()
                    if model.phoneError != nil {
                        Label("Needs attention", systemImage: "exclamationmark.circle").font(.callout)
                    } else if model.phone?.awaitingDevice == true {
                        Text("Finish setup on iPhone").font(.callout)
                    } else if model.phone?.awaitingMacView == true {
                        Text("Finish Mac view setup").font(.callout)
                    } else {
                        Text((model.phone?.mode ?? .off).label).font(.callout).foregroundStyle(.secondary)
                    }
                }
            }
            if model.calendar != nil && !model.twoWay && !model.disconnecting {
                VStack(alignment: .leading, spacing: 6) {
                    Button { Task { await model.enableTwoWay() } } label: {
                        Label("Enable Two-Way Sync", systemImage: "arrow.left.arrow.right")
                    }
                    .disabled(model.notice != nil)
                    Text("Optional preview. Send edits from **Outlook (On My Mac)** back to Outlook. Private Busy time works independently.")
                        .font(.callout).foregroundStyle(.secondary).fixedSize(horizontal: false, vertical: true)
                    if let error = model.twoWayError {
                        Label(error, systemImage: "exclamationmark.circle").fixedSize(horizontal: false, vertical: true)
                    }
                }
            }
            if let approval = model.approvalHelp {
                ApprovalHelp(approval: approval, required: model.requiredApproval == approval,
                             retryButton: model.retryButton(for: approval))
            }
            if model.connected && !model.disconnecting {
                Divider()
                LoginItemControl(login: model.login)
                SyncAlertsControl(alerts: model.alerts)
                Divider()
                HStack {
                    ConnectionTestButton(model: model)
                    Button("Account…") { showAccount = true }
                    Spacer()
                }
            }
            if model.twoWay {
                Text("Testing briefly creates a free appointment with no guests, checks edits in both directions, then removes it.")
                    .font(.callout).foregroundStyle(.secondary)
            }
            if model.pendingProbe != nil && model.notice == nil {
                Text("A temporary test appointment is awaiting cleanup. Sync Now or Test My Connection will retry.")
                    .font(.callout)
            }
            AboutButton(service: model.updates, presenting: $showAbout)
        }
        .padding(24)
        .frame(width: 510)
        .fixedSize(horizontal: true, vertical: true)
        .sheet(isPresented: $showMeetings) { MeetingView(model: model) }
        .sheet(isPresented: $showPhone) { PhoneSettingsView(model: model) }
        .sheet(isPresented: $showAvailability) { BusySettingsView(model: model) }
        .sheet(isPresented: $showOverlaps) { OverlapView(overlaps: model.overlaps) }
        .sheet(isPresented: $showAccount) { AccountSettingsView(model: model) }
        .sheet(isPresented: $showAbout) { AboutSettingsView(service: model.updates) }
        .onAppear {
            if model.takeLaunchTestWindow() { openWindow(id: "connection-test") }
        }
        .onChange(of: model.closeSetupAfterLogin, initial: true) { _, close in
            if close {
                model.closeSetupAfterLogin = false
                dismiss()
            }
        }
    }
}

private struct AboutButton: View {
    @ObservedObject var service: UpdateService
    @Binding var presenting: Bool
    var body: some View {
        Button {
            presenting = true
        } label: {
            Label(service.version.map { "Update available · \($0)" } ?? "Privacy, terms and updates", systemImage: "info.circle")
        }.buttonStyle(.link).font(.callout)
    }
}

private struct AccountSettingsView: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.dismiss) private var dismiss
    @State private var action: AccountAction?

    private enum AccountAction: String, Identifiable {
        case stop = "Turn Off Editing", disconnect = "Disconnect", forget = "Forget Locally"
        var id: String { rawValue }
        var detail: String {
            switch self {
            case .stop: return "Outlook will replace any unsynced edits to linked events. Save pending edits first. Private Busy time will keep syncing."
            case .disconnect: return "Remove upcoming Busy blocks created by Syncalo, its iCloud copies and unchanged Mac copies. Syncalo clears its local account data. Original calendar events stay in place. You can connect another account afterward."
            case .forget: return "Use only if you lost access. This erases local settings and tracking records. All calendar copies and Busy blocks stay in place. Remove calendar copies manually. If you connect this account again, Outlook Availability can take over the Busy blocks."
            }
        }
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 14) {
            Label("Account and privacy", systemImage: "person.crop.circle").font(.title2.bold())
            Text(verbatim: model.email).textSelection(.enabled)
            Divider()
            if !model.disconnecting {
                Button("Reset Sync") { Task { await model.resetSync() } }
                Text("Rebuild refresh history while keeping your sign-in, calendars and Busy blocks linked.")
                    .font(.callout).foregroundStyle(.secondary)
                if model.twoWay {
                    Button("Turn Off Two-Way Editing…") { action = .stop }
                }
                Divider()
            }
            Text("Switch accounts").font(.headline)
            Text("Disconnect first, then sign in with another work email. Keep this Mac awake until cleanup finishes.").font(.callout)
            HStack {
                Button(model.disconnecting ? "Continue Disconnect" : "Disconnect…", role: .destructive) {
                    if model.disconnecting { Task { await model.disconnect() } }
                    else { action = .disconnect }
                }
                if model.disconnecting || model.error != nil || model.pendingProbe != nil {
                    Button("Forget Locally…") { action = .forget }
                }
            }
            Text("Disconnecting leaves Microsoft permissions in place. You can review or revoke them in Microsoft My Apps.")
                .font(.callout).foregroundStyle(.secondary)
            if !MicrosoftApp.registered {
                Text("This preview uses the shared Microsoft Graph Command Line Tools sign-in. Revoking access may affect other tools.")
                    .font(.callout).foregroundStyle(.secondary)
            }
            Link("Manage Microsoft permissions", destination: URL(string: "https://myapps.microsoft.com/")!)
            if let message = model.notice {
                HStack { ProgressView().controlSize(.small); Text(message) }
            } else if let result = model.error ?? model.accountMessage {
                Text(result).font(.callout).fixedSize(horizontal: false, vertical: true)
            }
            HStack { Spacer(); Button("Done") { dismiss() }.keyboardShortcut(.cancelAction) }
        }
        .frame(width: 414, alignment: .leading).fixedSize(horizontal: false, vertical: true).padding(24)
        .disabled(model.notice != nil)
        .onChange(of: model.connected) { _, connected in if !connected { dismiss() } }
        .alert(item: $action) { chosen in
            Alert(title: Text(chosen.rawValue + "?"), message: Text(chosen.detail),
                  primaryButton: .destructive(Text(chosen.rawValue)) {
                      Task {
                          if chosen == .stop { await model.resetSync(stopEditing: true) }
                          else { await model.disconnect(localOnly: chosen == .forget) }
                      }
                  }, secondaryButton: .cancel())
        }
    }
}

private struct BusySettingsView: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.dismiss) private var dismiss
    @State private var mode: BusyMode
    @State private var ids: Set<String>
    @State private var includeAllDay: Bool
    @State private var includeFree: Bool
    @State private var limitHours: Bool
    @State private var hours: ProtectedHours
    @State private var before: Int
    @State private var after: Int
    @State private var choices = [BusyCalendarChoice]()
    @State private var selectionError: String?
    @State private var missingChoices = false
    @State private var confirmTakeOver = false

    init(model: BridgeModel) {
        self.model = model
        _mode = State(initialValue: model.busySelection.mode)
        _ids = State(initialValue: Set(model.busySelection.calendars))
        _includeAllDay = State(initialValue: model.busySelection.includeAllDay)
        _includeFree = State(initialValue: model.busySelection.includeFree)
        _limitHours = State(initialValue: model.busySelection.hours != nil)
        _hours = State(initialValue: model.busySelection.hours ?? ProtectedHours())
        _before = State(initialValue: model.busySelection.before)
        _after = State(initialValue: model.busySelection.after)
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 10) {
            Label("Block time in Outlook", systemImage: "calendar.badge.clock").font(.title2.bold())
            Text("Outlook shows your Apple events as private **Busy** time. Titles, notes, guests and locations stay private.")
            Picker("Apple calendars", selection: $mode) {
                ForEach(BusyMode.allCases, id: \.self) { Text($0.label).tag($0) }
            }.pickerStyle(.segmented).labelsHidden()
            if mode == .selected {
                if missingChoices {
                    Text("A saved calendar is unavailable. Reconnect it or save a new selection using the calendars below.")
                        .font(.callout)
                }
                List(choices) { calendar in
                    Toggle(isOn: Binding(get: { ids.contains(calendar.id) }, set: { enabled in
                        if enabled { ids.insert(calendar.id) } else { ids.remove(calendar.id) }
                    })) { Text(calendar.title + " · " + calendar.source) }
                }.frame(height: 110)
            }
            if mode != .off {
                Divider()
                Toggle("Protect only certain hours", isOn: $limitHours)
                if limitHours { HoursEditor(hours: $hours) }
                HStack {
                    TravelPicker(title: "Travel time before", minutes: $before)
                    TravelPicker(title: "after", minutes: $after)
                }
                VStack(alignment: .leading, spacing: 5) {
                    Toggle("Include all-day events", isOn: $includeAllDay)
                    Text(allDayHint).font(.callout).foregroundStyle(.secondary)
                }
                Toggle("Include timed events marked Free", isOn: $includeFree)
                Text("Covers the next year. Syncalo skips invitations you declined and time already booked in Outlook.")
                    .font(.callout).foregroundStyle(.secondary)
                Divider()
                if let preview = model.preview, preview.selection == draft {
                    VStack(alignment: .leading, spacing: 3) {
                        Text(preview.result.summary).font(.callout.weight(.medium))
                        ForEach(preview.result.next.prefix(3), id: \.self) { span in
                            Text(spanText(span)).font(.callout).foregroundStyle(.secondary)
                        }
                    }
                } else if let error = model.previewError {
                    Label(error, systemImage: "exclamationmark.circle").font(.callout)
                }
                if !changed, let earlier = model.busyStatus?.earlier, earlier > 0 {
                    VStack(alignment: .leading, spacing: 5) {
                        Text("Outlook has \(earlier) Busy \(earlier == 1 ? "block" : "blocks") from another Mac or an earlier setup. If neither Syncalo nor Calendar Bridge still runs there, take over to keep them up to date from this Mac.")
                            .font(.callout)
                        Button("Take Over…") { confirmTakeOver = true }
                            .confirmationDialog("Have Syncalo and Calendar Bridge stopped running on your other Macs?", isPresented: $confirmTakeOver) {
                                Button("Take Over Busy Blocks") { Task { await model.takeOverBusyBlocks() } }
                            }
                    }
                }
            } else if model.busySelection.mode != .off {
                Text("Saving Off removes Syncalo’s upcoming Busy blocks from Outlook.").font(.callout)
            }
            if let message = (mode == .off ? nil : selectionError) ?? model.busyError {
                Label(message, systemImage: "exclamationmark.circle").font(.callout)
            } else if !changed, let status = model.busyStatus {
                Label(status.message, systemImage: status.complete ? "checkmark.circle" : status.needsAttention ? "exclamationmark.circle" : "clock")
                    .font(.callout)
            }
            if model.requiredApproval == .availability {
                ApprovalHelp(approval: .availability, required: true, retryButton: "Save")
            }
            if let notice = model.notice { HStack { ProgressView().controlSize(.small); Text(notice).font(.callout) } }
            HStack {
                Button(changed ? "Cancel" : "Done") { dismiss() }.keyboardShortcut(.cancelAction)
                Spacer()
                if mode != .off {
                    Button("Preview") { let selection = draft; Task { await model.previewBusy(selection) } }
                        .disabled(model.notice != nil || !model.connected || !complete || !changed)
                }
                Button(!changed && model.busyNeedsAttention ? "Try Again" : "Save") {
                    let selection = draft
                    Task {
                        await model.setBusy(selection)
                        if model.busyError == nil && model.busySelection == selection { missingChoices = false }
                    }
                }
                .buttonStyle(.borderedProminent)
                .disabled(model.notice != nil || !model.connected || !complete
                          || (!changed && !model.busyNeedsAttention)
                          || (mode != .off && selectionError != nil))
            }
        }
        .padding(22).frame(width: 470).fixedSize(horizontal: false, vertical: true)
        .onAppear { model.clearPreview() }
        .onChange(of: model.connected, initial: true) { _, connected in
            guard connected else { return }
            mode = model.busySelection.mode
            ids = Set(model.busySelection.calendars)
            includeAllDay = model.busySelection.includeAllDay
            includeFree = model.busySelection.includeFree
            limitHours = model.busySelection.hours != nil
            hours = model.busySelection.hours ?? ProtectedHours()
            before = model.busySelection.before
            after = model.busySelection.after
            do {
                choices = try model.busyChoices()
                let available = Set(choices.map(\.id))
                missingChoices = !ids.isSubset(of: available)
                ids.formIntersection(available)
            } catch { selectionError = error.localizedDescription }
        }
    }

    private var allDayHint: String {
        if includeAllDay { return "All-day events like holidays can block entire days in Outlook." }
        if model.busySelection.includeAllDay {
            return "Saving removes upcoming Busy time created only by all-day events."
        }
        return "All-day events like holidays won’t block time in Outlook."
    }

    private var draft: BusySelection {
        guard mode != .off else { return BusySelection() }
        return BusySelection(mode: mode, calendars: mode == .selected ? ids.sorted() : [],
                             includeAllDay: includeAllDay, includeFree: includeFree,
                             hours: limitHours ? hours : nil, before: before, after: after)
    }

    private var complete: Bool { !(mode == .selected && ids.isEmpty) && (!limitHours || hours.valid) }

    private func spanText(_ span: BusyPreview.Span) -> String {
        let start = Date(timeIntervalSince1970: TimeInterval(span.start))
        let end = Date(timeIntervalSince1970: TimeInterval(span.end))
        let sameDay = Calendar.current.isDate(start, inSameDayAs: end)
        return start.formatted(date: .abbreviated, time: .shortened) + " to "
            + end.formatted(date: sameDay ? .omitted : .abbreviated, time: .shortened)
    }

    private var changed: Bool { draft != model.busySelection }
}

private struct TravelPicker: View {
    let title: LocalizedStringKey
    @Binding var minutes: Int

    var body: some View {
        Picker(title, selection: $minutes) {
            ForEach(BusySelection.travel, id: \.self) { Text($0 == 0 ? "None" : "\($0) min").tag($0) }
        }.pickerStyle(.menu).fixedSize()
    }
}

private struct HoursEditor: View {
    @Binding var hours: ProtectedHours

    private func clock(_ minutes: Int) -> String {
        // The reference date is midnight in GMT, so the offset reads as a clock time.
        Date(timeIntervalSinceReferenceDate: TimeInterval(minutes % 1440 * 60))
            .formatted(Date.FormatStyle(date: .omitted, time: .shortened, timeZone: .gmt))
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 8) {
            HStack(spacing: 5) {
                ForEach(ProtectedHours.ordered(firstWeekday: Calendar.current.firstWeekday), id: \.self) { day in
                    Toggle(Calendar.current.shortStandaloneWeekdaySymbols[day % 7], isOn: Binding(
                        get: { hours.days.contains(day) }, set: { hours.set(day, $0) }
                    )).toggleStyle(.button).accessibilityLabel(Calendar.current.standaloneWeekdaySymbols[day % 7])
                }
            }
            HStack {
                Picker("From", selection: $hours.start) {
                    ForEach(ProtectedHours.starts, id: \.self) { Text(clock($0)).tag($0) }
                }.pickerStyle(.menu).fixedSize()
                Picker("to", selection: $hours.end) {
                    ForEach(ProtectedHours.ends, id: \.self) { Text(clock($0)).tag($0) }
                }.pickerStyle(.menu).fixedSize()
                if hours.overnight { Text("next day").font(.callout).foregroundStyle(.secondary) }
            }
            if !hours.valid {
                Text(hours.days.isEmpty ? "Choose at least one day." : "Choose different start and end times.").font(.callout)
            }
        }.padding(.leading, 20)
    }
}

private struct PhoneSettingsView: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.dismiss) private var dismiss
    @State private var selection: PhoneMode
    @State private var confirmCleanup = false

    init(model: BridgeModel) {
        self.model = model
        _selection = State(initialValue: model.phone?.mode ?? .off)
    }

    var body: some View {
        VStack(alignment: .leading, spacing: 15) {
            Label("View Outlook on your iPhone", systemImage: "iphone").font(.title2.weight(.semibold))
            if (model.phone?.mode ?? .off) == .off {
                Text("First, look for a work meeting by name in Calendar on your iPhone. If it’s already there, leave the iCloud copy **Off** to see it once.")
            }
            VStack(alignment: .leading, spacing: 6) {
                Text("Copy to iCloud").font(.callout.weight(.medium))
                Picker("Copy to iCloud", selection: $selection) {
                    ForEach(PhoneMode.allCases) { mode in Text(mode.label).tag(mode) }
                }.pickerStyle(.segmented).labelsHidden()
            }
            switch selection {
            case .off:
                if let phone = model.phone, phone.mode != .off {
                    Text("Saving Off removes the events Syncalo created in the current iCloud calendar. To hide them on just your iPhone, uncheck **\(phone.displayTitle ?? phone.setupName)** in **Calendar → Calendars** on the phone.")
                }
            case .busy:
                Text("Each occupied time appears in iCloud as **Busy** with its Outlook reminder. Use Outlook for meeting details and invitations.")
            case .details:
                Text("Meeting titles, locations, times and reminders are copied to iCloud. Private events appear as **Private event**. Use Outlook for edits and invitations.")
            }
            if let phone = model.phone, phone.mode != .off, selection != .off {
                if phone.awaitingDevice {
                    if let check = phone.pairing {
                        Text("On your iPhone, open **\(check.title)** in the new calendar on **\(check.start.formatted(date: .abbreviated, time: .shortened))**. Rename it **Ready** and tap **Done**, then return here to set up your Mac view.")
                    } else {
                        Text("Use the same Apple Account on both devices. On iPhone, open **Calendar → Calendars → Add Calendar → Add Calendar**. Use the name below, select **iCloud** and tap **Done** to create a private calendar.")
                        Text(verbatim: phone.setupName).font(.headline).textSelection(.enabled)
                    }
                    Button(phone.pairing == nil ? "Check Now" : "Check Again for the Test") {
                        model.updatePhone(action: .retryTest)
                    }
                    .disabled(model.notice != nil || !model.connected)
                } else {
                    if phone.awaitingMacView {
                        Label("Your iPhone is connected", systemImage: "checkmark.circle")
                            .font(.headline)
                    } else if let date = phone.lastVerified, !phone.needsUpdate {
                        Text("\(phone.items.count) copies read back on this Mac · \(date.formatted(date: .abbreviated, time: .shortened))")
                            .font(.callout).foregroundStyle(.secondary)
                    }
                    Text("On iPhone, open **Calendar → Calendars**. If another calendar shows the same meetings by name, keep it checked and uncheck **\(phone.displayTitle ?? phone.setupName)** under **iCloud**. If you rely on Syncalo, keep its calendar checked. Tap **Done**.")
                    Text("On this Mac, choose **View → Show Calendar List** in Calendar. Keep **Outlook (On My Mac)** checked and uncheck **\(phone.displayTitle ?? phone.setupName)** under **iCloud**.")
                        .font(.callout)
                    Button("Open Calendar on Mac") { model.openCalendar() }
                }
            }
            if !(model.phone?.previous ?? []).isEmpty {
                Text("Earlier copies are paused. If **Outlook (iPhone)** is listed in the Mac sidebar, uncheck it too.").font(.callout)
                Button("Remove Previous Syncalo Copies…") { confirmCleanup = true }
                    .disabled(model.notice != nil)
                    .confirmationDialog("Remove the events Syncalo created in the previous calendar?", isPresented: $confirmCleanup) {
                        Button("Remove Previous Syncalo Copies", role: .destructive) { model.updatePhone(action: .removePrevious) }
                    }
            }
            if let error = model.phoneError { Label(error, systemImage: "exclamationmark.circle") }
            Link("How to subscribe using an Outlook ICS link", destination:
                URL(string: "https://github.com/Mreiffy/outlook-calendar-bridge#connect-apple-calendar-on-iphone")!)
                .font(.callout)
            HStack {
                Button("Done") { dismiss() }.keyboardShortcut(.cancelAction)
                Spacer()
                if let phone = model.phone, phone.awaitingMacView, selection == phone.mode, let id = phone.calendarID {
                    Button("Confirm Mac View and Sync") { model.updatePhone(action: .confirmMacView(calendarID: id)) }
                        .buttonStyle(.borderedProminent)
                        .disabled(!model.connected || model.notice != nil)
                } else {
                    Button(selection == model.phone?.mode && model.phoneError != nil ? "Try Again" : "Save") {
                        model.updatePhone(choosing: selection)
                    }
                    .buttonStyle(.borderedProminent)
                    .disabled((selection == (model.phone?.mode ?? .off) && model.phoneError == nil) ||
                              (selection != .off && (!model.connected || model.notice != nil)))
                }
            }
        }
        .fixedSize(horizontal: false, vertical: true)
        .padding(24).frame(width: 460)
        .onChange(of: model.phone?.mode) { _, mode in selection = mode ?? .off }
    }
}

private struct MainView: View {
    @ObservedObject var model: BridgeModel

    var body: some View {
        if model.previousRunning { PreviousAppView(model: model) } else { SetupView(model: model) }
    }
}

private struct PreviousAppView: View {
    @ObservedObject var model: BridgeModel
    @State private var quitting = false
    @State private var failed = false

    var body: some View {
        VStack(alignment: .leading, spacing: 16) {
            Text("Calendar Bridge is still running").font(.title2.bold())
            Text("Syncalo is the new name for Calendar Bridge. Only one of them can sync your calendars, so Syncalo is waiting.")
                .fixedSize(horizontal: false, vertical: true)
            Text("Your account, calendars and Busy blocks carry over. Afterward, move Calendar Bridge from Applications to the Trash so it doesn’t open again.")
                .fixedSize(horizontal: false, vertical: true)
            if failed {
                Text("Calendar Bridge didn’t quit. Choose Quit Calendar Bridge from its menu bar icon.")
                    .foregroundStyle(Color.orange).fixedSize(horizontal: false, vertical: true)
            }
            HStack {
                Button("Quit It and Continue") {
                    quitting = true
                    Task {
                        failed = await !model.replacePrevious()
                        quitting = false
                    }
                }
                .buttonStyle(.borderedProminent)
                .keyboardShortcut(.defaultAction)
                Button("Quit Syncalo") { NSApp.terminate(nil) }
                if quitting { ProgressView().controlSize(.small) }
            }
            .disabled(quitting)
        }
        .padding(24).frame(width: 465)
    }
}

private struct InstallView: View {
    var body: some View {
        VStack(alignment: .leading, spacing: 16) {
            Text("Move Syncalo to Applications").font(.title2.bold())
            Text("In the downloaded disk image, drag **Syncalo** onto **Applications**. Open the copy in Applications to connect your work calendar.")
                .fixedSize(horizontal: false, vertical: true)
            Button("Return to Finder") {
                let bundle = Bundle.main.bundleURL
                if bundle.path.hasPrefix("/Volumes/") {
                    NSWorkspace.shared.activateFileViewerSelecting([bundle])
                } else if let downloads = FileManager.default.urls(for: .downloadsDirectory, in: .userDomainMask).first {
                    NSWorkspace.shared.open(downloads)
                }
                NSApp.terminate(nil)
            }
            .buttonStyle(.borderedProminent)
            .keyboardShortcut(.defaultAction)
        }
        .padding(24).frame(width: 465)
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
            Text(model.checkTitle).font(.title2.bold()).accessibilityAddTraits(.isHeader)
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
                    }.frame(width: 18).accessibilityHidden(true)
                    VStack(alignment: .leading, spacing: 3) {
                        Text(step.rawValue).font(.headline)
                        Text(result.message).fixedSize(horizontal: false, vertical: true)
                    }
                }
                .accessibilityElement(children: .ignore)
                .accessibilityLabel("\(step.rawValue). \(result.state.description). \(result.message)")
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
    let required: Bool
    let retryButton: String
    @State private var copied = false
    @State private var expanded = false

    var body: some View {
        DisclosureGroup(isExpanded: $expanded) {
            VStack(alignment: .leading, spacing: 8) {
                Text("Paste this reason in Microsoft’s form and choose **Request approval**.")
                Text(approval.justification).textSelection(.enabled)
                Button(copied ? "Copied" : "Copy justification") {
                    NSPasteboard.general.clearContents()
                    copied = NSPasteboard.general.setString(approval.justification, forType: .string)
                }
                Text("After your administrator approves access, return here and choose **\(retryButton)**.")
            }
            .font(.callout)
            .fixedSize(horizontal: false, vertical: true)
            .padding(.top, 4)
        } label: {
            Text(required ? (approval == .view ? "Administrator approval required to view your calendar" : "Administrator approval required to write calendar events") : "Microsoft asking for admin approval?")
                .fontWeight(required ? .semibold : .regular)
        }
        .onAppear { if required { expanded = true } }
        .onChange(of: required) { expanded = required }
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
        if model.stopped { Text(model.stoppedReason) }
        if let summary = model.busySummary { Text("Outlook availability · \(summary)") }
        if !model.overlaps.isEmpty { Text(model.overlapSummary) }
        Divider()
        Button("Sync Now") { Task { await model.refresh() } }
            .disabled(model.calendar == nil || model.notice != nil || model.previousRunning)
        ConnectionTestButton(model: model).disabled(model.previousRunning)
        Button("Open Apple Calendar") { model.openCalendar() }
        Button("Open Syncalo…") {
            openWindow(id: "setup")
            NSApp.activate(ignoringOtherApps: true)
        }
        if model.connected && !model.disconnecting {
            Divider()
            LoginItemControl(login: model.login, inMenu: true)
        }
        Divider()
        Button("Quit Syncalo") { NSApp.terminate(nil) }
    }
}

private struct BridgeMenuIcon: View {
    @ObservedObject var model: BridgeModel

    var body: some View {
        Label(model.needsAttention ? "Syncalo needs attention" : "Syncalo",
              systemImage: model.needsAttention ? "calendar.badge.exclamationmark" : "calendar.badge.clock")
    }
}

private struct MeetingView: View {
    @ObservedObject var model: BridgeModel
    @Environment(\.dismiss) private var dismiss
    @State private var search = ""

    private func openInOutlook(_ link: String?) {
        guard let url = MacEventURL.outlook(link) else { return }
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
        let workspace = NSWorkspace.shared.notificationCenter
        workspace.addObserver(self, selector: #selector(refreshOnWake), name: NSWorkspace.didWakeNotification, object: nil)
        workspace.addObserver(self, selector: #selector(appActivated(_:)), name: NSWorkspace.didActivateApplicationNotification, object: nil)
        workspace.addObserver(self, selector: #selector(appLaunched(_:)), name: NSWorkspace.didLaunchApplicationNotification, object: nil)
        workspace.addObserver(self, selector: #selector(appQuit(_:)), name: NSWorkspace.didTerminateApplicationNotification, object: nil)
        let atLogin = LoginItem.isLoginLaunch(NSAppleEventManager.shared().currentAppleEvent)
        Task { await model.start(atLogin: atLogin) }
    }

    func applicationDidBecomeActive(_ notification: Notification) {
        model.login.refresh()
    }

    @objc private func refreshOnWake() {
        Task { await model.woke() }
    }

    private func isPrevious(_ notification: Notification) -> Bool {
        let app = notification.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication
        return app?.bundleIdentifier == PreviousInstall.bundleID
    }

    @objc private func appLaunched(_ notification: Notification) {
        if isPrevious(notification) { model.previousLaunched() }
    }

    @objc private func appQuit(_ notification: Notification) {
        if isPrevious(notification) { Task { if await PreviousInstall.gone() { await model.previousQuit() } } }
    }

    @objc private func appActivated(_ notification: Notification) {
        model.login.refresh()
        let app = notification.userInfo?[NSWorkspace.applicationUserInfoKey] as? NSRunningApplication
        if app?.bundleIdentifier == "com.apple.iCal" { Task { await model.refreshIfDue() } }
    }

    func applicationShouldTerminateAfterLastWindowClosed(_ sender: NSApplication) -> Bool {
        false
    }
}

#if !BRIDGE_TESTS
@main
#endif
struct SyncaloApp: App {
    @NSApplicationDelegateAdaptor(BridgeAppDelegate.self) private var delegate

    var body: some Scene {
        Window("Syncalo", id: "setup") {
            if delegate.model.runningFromInstaller { InstallView() }
            else { MainView(model: delegate.model) }
        }
        .windowResizability(.contentSize)
        Window("Test My Connection", id: "connection-test") {
            ConnectionTestView(model: delegate.model)
        }
        .windowResizability(.contentSize)
        MenuBarExtra(isInserted: .constant(!delegate.model.runningFromInstaller)) {
            BridgeMenu(model: delegate.model)
        } label: {
            BridgeMenuIcon(model: delegate.model)
        }
    }
}
