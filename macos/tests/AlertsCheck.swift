import Foundation

@main
struct AlertsCheck {
    static func main() throws {
        let start = Date(timeIntervalSince1970: 2_000_000_000)
        func at(_ hours: Double) -> Date { start.addingTimeInterval(hours * 3600) }
        func health(success: Double?, awake: Double = 0, user: Bool = false, alerted: Double? = nil) -> SyncHealth {
            SyncHealth(lastSuccess: success.map(at), awakeSince: at(awake), needsUser: user, lastAlert: alerted.map(at))
        }
        // A short network outage stays quiet. A long one produces one alert.
        precondition(!health(success: 1).shouldAlert(at: at(2.9)))
        precondition(health(success: 1).shouldAlert(at: at(3)))
        precondition(!health(success: 1, alerted: 3).shouldAlert(at: at(9)))
        precondition(health(success: 1, alerted: 3).stopped(at: at(9)))
        // Recovery arms the next alert.
        precondition(health(success: 10, alerted: 3).shouldAlert(at: at(12)))
        // Nights and weekends asleep are normal. The first minutes after wake are for catching up.
        precondition(!health(success: 0, awake: 12).stopped(at: at(12.5)))
        precondition(!health(success: 0, awake: 72).stopped(at: at(72.1)))
        // Short sessions on a broken connection must not reset the clock forever.
        precondition(health(success: 0, awake: 72).stopped(at: at(72.2)))
        // An expired sign-in never fixes itself.
        precondition(health(success: 1, user: true).shouldAlert(at: at(1.01)))
        precondition(!health(success: 1, user: true, alerted: 1.01).shouldAlert(at: at(5)))
        // A new installation has no history to be late against.
        precondition(!health(success: nil).stopped(at: at(1.9)))
        precondition(health(success: nil).shouldAlert(at: at(2)))
        precondition(!health(success: nil, alerted: 2).shouldAlert(at: at(3)))

        func overlap(_ name: String, _ hour: Double) throws -> WorkOverlap {
            let json = "{\"start\":\(Int(at(hour).timeIntervalSince1970)),\"end\":\(Int(at(hour + 1).timeIntervalSince1970)),\"local\":\"\(name)\",\"work\":\"meeting\"}"
            return WorkOverlap(try JSONDecoder().decode(BusyOverlap.self, from: Data(json.utf8)), work: nil, personal: name)
        }
        var memory = OverlapMemory()
        let dentist = try overlap("Dentist", 5), school = try overlap("School", 6), later = try overlap("Dentist", 29)
        precondition(memory.news(in: [dentist], at: start).isEmpty)
        precondition(memory.news(in: [dentist, school], at: start) == [school])
        // An unavailable calendar can hide an overlap briefly. It is not news when it returns.
        precondition(memory.news(in: [], at: start).isEmpty)
        precondition(memory.news(in: [dentist, school, later], at: start) == [later])
        let saved = try JSONDecoder().decode(OverlapMemory.self, from: JSONEncoder().encode(memory))
        precondition(saved == memory)
        precondition(memory.news(in: [], at: at(10)).isEmpty && memory.seen?.count == 1)

        let unnamed = WorkOverlap(try JSONDecoder().decode(BusyOverlap.self, from: Data(#"{"start":1,"end":2,"local":"a","work":"b"}"#.utf8)),
                                  work: nil, personal: "")
        precondition(unnamed.work == "A work meeting" && unnamed.personal == "a personal event")
        print("Verified alert timing, one alert per interruption, and overlap memory.")
    }
}
