import AppKit
import AuthenticationServices
import CryptoKit
import Foundation
import Security

// Set at build time for registered distributions. Community builds retain the
// existing Microsoft Graph PowerShell consent until a publisher is configured.
enum MicrosoftApp {
    static var clientID: String? { Bundle.main.object(forInfoDictionaryKey: "BridgeClientID") as? String }
    static var registered: Bool { clientID != nil }
    static var name: String { registered ? "Calendar Bridge" : "Microsoft Graph Command Line Tools" }
    static var scheme: String { "msauth." + (Bundle.main.bundleIdentifier ?? "local.outlook-calendar-bridge.app") }
    static var redirect: String { scheme + "://auth" }

    static func encoded(_ data: Data) -> String {
        data.base64EncodedString().replacingOccurrences(of: "+", with: "-")
            .replacingOccurrences(of: "/", with: "_").replacingOccurrences(of: "=", with: "")
    }

    static func challenge(_ verifier: String) -> String {
        encoded(Data(SHA256.hash(data: Data(verifier.utf8))))
    }

    static func form(_ fields: [String: String]) -> String {
        let allowed = CharacterSet(charactersIn: "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-._~")
        return fields.keys.sorted().map {
            $0 + "=" + (fields[$0]?.addingPercentEncoding(withAllowedCharacters: allowed) ?? "")
        }.joined(separator: "&")
    }

    static func reply(_ url: URL, state: String) -> [String: String]? {
        guard url.scheme == scheme, url.host == "auth", url.path.isEmpty, url.fragment == nil,
              url.port == nil, url.user == nil, url.password == nil,
              let items = URLComponents(url: url, resolvingAgainstBaseURL: false)?.queryItems else { return nil }
        var values = [String: String]()
        for item in items {
            guard values[item.name] == nil else { return nil }
            values[item.name] = item.value ?? ""
        }
        guard !state.isEmpty, values["state"] == state else { return nil }
        return values
    }
}

private struct SessionProblem: LocalizedError {
    let message: String
    init(_ text: String) { message = text }
    var errorDescription: String? { message }
}

private struct SignInStore {
    let id: String
    let email: String
    private var query: [String: Any] {
        [kSecClass as String: kSecClassGenericPassword,
         kSecAttrService as String: "Calendar Bridge Microsoft sign-in " + id,
         kSecAttrAccount as String: MicrosoftApp.challenge(email.lowercased())]
    }
    private var failure: SessionProblem { SessionProblem("Unable to update this account in Mac Keychain. Unlock the login keychain and try again.") }

    func read() throws -> String? {
        var request = query
        request[kSecReturnData as String] = true
        var item: CFTypeRef?
        let status = SecItemCopyMatching(request as CFDictionary, &item)
        if status == errSecItemNotFound { return nil }
        guard status == errSecSuccess, let bytes = item as? Data else { throw failure }
        return String(data: bytes, encoding: .utf8)
    }

    func replace(_ value: String) throws {
        let attributes: [String: Any] = [kSecValueData as String: Data(value.utf8)]
        var status = SecItemUpdate(query as CFDictionary, attributes as CFDictionary)
        if status == errSecItemNotFound {
            var add = query.merging(attributes) { _, rhs in rhs }
            add[kSecAttrAccessible as String] = kSecAttrAccessibleWhenUnlockedThisDeviceOnly
            status = SecItemAdd(add as CFDictionary, nil)
        }
        guard status == errSecSuccess else { throw failure }
    }

    func remove() throws {
        let status = SecItemDelete(query as CFDictionary)
        guard status == errSecSuccess || status == errSecItemNotFound else { throw failure }
    }
}

private final class TokenSessionDelegate: NSObject, URLSessionTaskDelegate {
    func urlSession(_ session: URLSession, task: URLSessionTask, willPerformHTTPRedirection response: HTTPURLResponse,
                    newRequest request: URLRequest, completionHandler: @escaping (URLRequest?) -> Void) {
        completionHandler(nil)
    }
}

@MainActor
final class MicrosoftSignIn: NSObject, ASWebAuthenticationPresentationContextProviding {
    private let authority = "https://login.microsoftonline.com/organizations/oauth2/v2.0/"
    private var browser: ASWebAuthenticationSession?
    private var access: (email: String, write: Bool, expires: Date, token: Data)?
    private var pending: (SignInStore, String)?
    var email = ""
    var editing = false
    var availability = false

    func presentationAnchor(for session: ASWebAuthenticationSession) -> ASPresentationAnchor {
        NSApp.keyWindow ?? NSApp.mainWindow ?? ASPresentationAnchor()
    }

    private func randomString() throws -> String {
        var bytes = [UInt8](repeating: 0, count: 32)
        guard SecRandomCopyBytes(kSecRandomDefault, bytes.count, &bytes) == errSecSuccess else {
            throw SessionProblem("Could not start Microsoft sign-in. Please try again.")
        }
        return MicrosoftApp.encoded(Data(bytes))
    }

    private func signIn(id: String, email: String, scope: String) async throws -> [String: String] {
        let state = try randomString()
        let verifier = try randomString()
        let fields = ["client_id": id, "response_type": "code", "response_mode": "query",
                      "redirect_uri": MicrosoftApp.redirect, "scope": scope, "login_hint": email,
                      "state": state, "code_challenge": MicrosoftApp.challenge(verifier), "code_challenge_method": "S256"]
        guard let url = URL(string: authority + "authorize?" + MicrosoftApp.form(fields)) else {
            throw BridgeProcessError.signInRequired
        }
        defer { browser = nil }
        let callback: URL = try await withCheckedThrowingContinuation { continuation in
            let session = ASWebAuthenticationSession(url: url, callbackURLScheme: MicrosoftApp.scheme) { url, _ in
                if let url { continuation.resume(returning: url) }
                else { continuation.resume(throwing: SessionProblem("Microsoft sign-in was cancelled. No change was made.")) }
            }
            session.presentationContextProvider = self
            session.prefersEphemeralWebBrowserSession = true
            browser = session
            if !session.start() { continuation.resume(throwing: BridgeProcessError.signInRequired) }
        }
        guard let response = MicrosoftApp.reply(callback, state: state) else { throw BridgeProcessError.signInRequired }
        if response["error"] != nil {
            throw BridgeProcess.failure(for: "connect", output: [response["error"], response["error_description"]].compactMap { $0 }.joined(separator: " "))
        }
        guard let code = response["code"], !code.isEmpty else { throw BridgeProcessError.signInRequired }
        return ["grant_type": "authorization_code", "code": code, "code_verifier": verifier, "redirect_uri": MicrosoftApp.redirect]
    }

    func authorize(_ arguments: [String]) async throws -> Data? {
        guard let id = MicrosoftApp.clientID, let action = arguments.first,
              ["connect", "refresh", "sync-busy", "preview-busy", "sync-two-way", "set-busy-sources", "enable-two-way", "connection-test"].contains(action) else { return nil }
        if action == "set-busy-sources", arguments.contains("off") { return nil }
        let address = action == "connect" ? arguments.last ?? "" : email
        guard !address.isEmpty, UUID(uuidString: id) != nil else { throw BridgeProcessError.signInRequired }
        let store = SignInStore(id: id, email: address)
        let write = editing || ["enable-two-way", "set-busy-sources", "sync-busy", "sync-two-way", "connection-test"].contains(action)
            || (action == "connect" && availability)
        let interactive = ["connect", "enable-two-way", "set-busy-sources"].contains(action)
        if !interactive, let access, access.email == address, access.write == write, access.expires > Date() {
            return access.token
        }
        let permission = write ? "Calendars.ReadWrite" : "Calendars.ReadBasic"
        let scope = "offline_access https://graph.microsoft.com/" + permission
        var fields: [String: String]
        if interactive {
            fields = try await signIn(id: id, email: address, scope: scope)
        } else {
            guard let refresh = try store.read() else { throw BridgeProcessError.signInRequired }
            fields = ["grant_type": "refresh_token", "refresh_token": refresh]
        }
        fields["client_id"] = id
        fields["scope"] = scope
        var request = URLRequest(url: URL(string: authority + "token")!, timeoutInterval: 35)
        request.httpMethod = "POST"
        request.setValue("application/x-www-form-urlencoded", forHTTPHeaderField: "Content-Type")
        request.httpBody = Data(MicrosoftApp.form(fields).utf8)
        let session = URLSession(configuration: .ephemeral, delegate: TokenSessionDelegate(), delegateQueue: nil)
        defer { session.finishTasksAndInvalidate() }
        let (data, response) = try await session.data(for: request)
        guard let result = try JSONSerialization.jsonObject(with: data) as? [String: Any] else { throw BridgeProcessError.signInRequired }
        guard (response as? HTTPURLResponse)?.statusCode == 200,
              let token = result["access_token"] as? String, !token.isEmpty,
              let lifetime = result["expires_in"] as? Int,
              let granted = result["scope"] as? String,
              granted.split(separator: " ").contains(where: { $0 == permission || (!write && $0 == "Calendars.ReadWrite") }) else {
            if !interactive { throw BridgeProcessError.signInRequired }
            throw BridgeProcess.failure(for: action, output: result["error_description"] as? String ?? "")
        }
        // Persist only after the signed-in mailbox has passed the helper's owner check.
        if let refresh = result["refresh_token"] as? String { pending = (store, refresh) }
        else if interactive { throw BridgeProcessError.signInRequired }
        let bytes = Data(token.utf8)
        access = (address, write, Date().addingTimeInterval(TimeInterval(lifetime - 180)), bytes)
        return bytes
    }

    func commit() throws {
        if let (store, value) = pending { try store.replace(value) }
        pending = nil
    }

    func discard() { pending = nil; access = nil }

    func forget() throws {
        if let id = MicrosoftApp.clientID, !email.isEmpty { try SignInStore(id: id, email: email).remove() }
        discard()
        email = ""
        editing = false
        availability = false
    }
}
