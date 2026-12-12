import Foundation

@main
struct ProductCheck {
    static func main() throws {
        // RFC 7636, Appendix B.
        precondition(MicrosoftApp.challenge("dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk") ==
                     "E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM")
        precondition(MicrosoftApp.form(["a": "x+y & z"]) == "a=x%2By%20%26%20z")
        let callback = URL(string: MicrosoftApp.redirect + "?code=sample&state=unit")!
        precondition(MicrosoftApp.reply(callback, state: "unit")?["code"] == "sample")
        precondition(MicrosoftApp.reply(callback, state: "different") == nil)
        let duplicate = URL(string: callback.absoluteString + "&state=unit")!
        precondition(MicrosoftApp.reply(duplicate, state: "unit") == nil)
        let preview = CommunityRelease.Asset(name: "Calendar-Bridge.dmg", state: "uploaded")
        let releases = [CommunityRelease(tag_name: "v0.9.0", draft: false, assets: [preview]),
                        CommunityRelease(tag_name: "v0.10.0", draft: false, assets: [preview]),
                        CommunityRelease(tag_name: "v8.1.1", draft: true, assets: [preview]),
                        CommunityRelease(tag_name: "v8.1.2", draft: false, assets: []),
                        CommunityRelease(tag_name: "v7.8.9-beta1", draft: false, assets: [preview])]
        precondition(CommunityRelease.latest(in: releases, installed: "0.9.0") == "0.10.0")
        precondition(CommunityRelease.latest(in: releases, installed: "0.10.0") == nil)
        print("Verified Microsoft return matching, PKCE, form encoding and update selection.")
    }
}
