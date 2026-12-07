import Foundation

@main
struct MacEventLinkCheck {
    static func main() throws {
        let uid = String(repeating: "a", count: 64)
        let second = String(repeating: "b", count: 64)
        let original = "https://outlook.office.com/calendar/item"
        let meeting = "https://teams.microsoft.com/meet/sample?context=example"
        let destination = MacEventURL.destination(join: meeting, outlook: original)!
        precondition(destination.absoluteString == meeting)
        for invalid in ["file:///tmp/demo", "https://name@host.example/room", "x-outlook-calendar-bridge://event/bad", "http://example.com"] {
            precondition(MacEventURL.destination(join: invalid, outlook: original)?.absoluteString == original)
        }
        precondition(MacEventURL.destination(join: nil, outlook: "https://outlook.office.com.example.org/fake") == nil)
        precondition(MacEventURL.destination(join: nil, outlook: nil) == nil)

        var index = MacEventLinks(calendarID: "local", accountKey: "example")
        let legacy = try MacEventURL.provisional(uid)
        precondition(index.uid(id: "one", url: legacy) == uid)
        precondition(index.ownsURL(id: "one", uid: uid, current: legacy))
        precondition(!index.ownsURL(id: "one", uid: second, current: legacy))
        let previous = URL(string: original)!
        let staged = [MacEventLinks.hash(previous)!, MacEventLinks.hash(destination)!]
        index.entries["one"] = .init(uid: uid, managed: Set(staged))
        index.entries["two"] = .init(uid: second, managed: [MacEventLinks.hash(destination)!])
        let reloaded = try JSONDecoder().decode(MacEventLinks.self, from: JSONEncoder().encode(index))
        precondition(reloaded.uid(id: "one", url: destination) == uid)
        precondition(reloaded.uid(id: "two", url: destination) == second)
        precondition(reloaded.uid(id: "unrelated", url: destination) == nil)
        precondition(reloaded.ownsURL(id: "one", uid: uid, current: previous))
        precondition(reloaded.ownsURL(id: "one", uid: uid, current: destination))
        precondition(!reloaded.ownsURL(id: "one", uid: uid, current: URL(string: "https://example.org/my-own-link")))
        print("Verified usable destinations, marker migration, shared meeting links and user-edited URLs.")
    }
}
