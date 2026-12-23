import AppKit
import ServiceManagement

private final class MockRegistration: LoginRegistration {
    var status: SMAppService.Status = .notRegistered
    var next: SMAppService.Status = .enabled
    var registrations = 0
    var removals = 0
    var fails = false
    func register() throws {
        registrations += 1
        if fails { throw CocoaError(.fileWriteNoPermission) }
        status = next
    }
    func unregister() async throws {
        removals += 1
        if fails { throw CocoaError(.fileWriteNoPermission) }
        status = .notRegistered
    }
}

@main
struct LoginItemCheck {
    @MainActor static func main() async {
        let service = MockRegistration()
        let login = LoginItem(service: service)
        precondition(!login.enabled && login.diagnostic == "off")
        await login.setEnabled(true)
        await login.setEnabled(true)
        precondition(login.enabled && service.registrations == 1 && login.guidance == nil)
        await login.setEnabled(false)
        await login.setEnabled(false)
        login.refresh()
        precondition(!login.enabled && service.removals == 1 && service.registrations == 1)

        service.next = .requiresApproval
        await login.setEnabled(true)
        await login.setEnabled(true)
        precondition(service.registrations == 2 && !login.enabled && login.guidance != nil)
        service.status = .enabled
        login.refresh()
        precondition(login.enabled && login.guidance == nil)
        service.status = .requiresApproval
        login.refresh()
        precondition(!login.enabled && login.diagnostic == "requiresApproval")
        await login.setEnabled(false)
        precondition(service.removals == 2 && login.status == .notRegistered)

        service.fails = true
        await login.setEnabled(true)
        precondition(!login.enabled && !login.changing && login.failure != nil)
        service.status = .enabled
        login.refresh()
        precondition(login.enabled && login.failure == nil)
        await login.setEnabled(false)
        precondition(login.enabled && login.failure != nil)
        service.status = .notFound
        login.refresh()
        await login.setEnabled(true)
        precondition(login.guidance != nil && !login.enabled && service.registrations == 4)

        // A new installation starts as notFound. The switch has to work the first time.
        let fresh = MockRegistration()
        fresh.status = .notFound
        let first = LoginItem(service: fresh)
        precondition(!first.enabled && first.guidance == nil)
        await first.setEnabled(false)
        precondition(fresh.removals == 0 && first.guidance == nil)
        await first.setEnabled(true)
        precondition(first.enabled && first.guidance == nil && fresh.registrations == 1)

        let event = NSAppleEventDescriptor(eventClass: AEEventClass(kCoreEventClass), eventID: AEEventID(kAEOpenApplication),
                                           targetDescriptor: nil, returnID: AEReturnID(kAutoGenerateReturnID),
                                           transactionID: AETransactionID(kAnyTransactionID))
        precondition(!LoginItem.isLoginLaunch(nil) && !LoginItem.isLoginLaunch(event))
        event.setParam(NSAppleEventDescriptor(enumCode: OSType(keyAELaunchedAsLogInItem)),
                       forKeyword: AEKeyword(keyAEPropData))
        precondition(LoginItem.isLoginLaunch(event))
        print("Verified Open at Login on/off, approval, external changes, failure handling and login launch detection.")
    }
}
