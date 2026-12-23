import EventKit
import Foundation

@main
struct AvailabilityCheck {
    static func main() throws {
        let store = EKEventStore()
        let event = EKEvent(eventStore: store)
        let midnight = Calendar.current.startOfDay(for: Date(timeIntervalSince1970: 2_000_000_000))
        event.startDate = midnight
        event.endDate = Calendar.current.date(byAdding: .day, value: 2, to: midnight)!
        for mode in [BusyMode.all, .selected] {
            let ids = mode == .selected ? ["sample"] : []
            var selection = BusySelection(mode: mode, calendars: ids)
            let args = ["set-busy-sources", "--owner", "owner", "--mode", mode.rawValue]
            let calendars = ids.flatMap { ["--calendar", $0] }
            precondition(selection.saveArguments(owner: "owner") == args + calendars)
            // Same two midnights, different Apple flag. Duration must not decide.
            event.isAllDay = false
            precondition(selection.includes(event))
            selection.includeFree = true
            precondition(selection.saveArguments(owner: "owner") == args + ["--include-free"] + calendars)
            selection.includeFree = false
            event.isAllDay = true
            precondition(!selection.includes(event))
            selection.includeAllDay = true
            precondition(selection.includes(event))
            precondition(selection.saveArguments(owner: "owner") == args + ["--include-all-day"] + calendars)
            let encoded = try JSONEncoder().encode(selection)
            let restored = try JSONDecoder().decode(BusySelection.self, from: encoded)
            precondition(restored == selection)
            event.url = URL(string: "x-outlook-calendar-bridge://event/sample")
            precondition(!selection.includes(event))
            event.url = nil
        }
        // Free decides for timed events only. Apple marks most all-day entries Free.
        for allDay in [false, true] {
            for free in [false, true] {
                let choice = BusySelection(mode: .all, includeAllDay: allDay, includeFree: free)
                for availability in [EKEventAvailability.notSupported, .busy, .free, .tentative, .unavailable] {
                    precondition(choice.includes(allDay: true, availability: availability, response: nil) == allDay)
                    precondition(choice.includes(allDay: false, availability: availability, response: .accepted)
                                 == (free || availability != .free))
                    // A declined invitation never blocks time, whatever the other rules say.
                    precondition(!choice.includes(allDay: false, availability: availability, response: .declined))
                    precondition(!choice.includes(allDay: true, availability: availability, response: .declined))
                }
            }
        }
        event.availability = .free
        print("EventKit reports availability \(event.availability.rawValue) for a Free event without a calendar.")
        var rules = BusySelection(mode: .all, includeFree: true, hours: ProtectedHours(), before: 15, after: 30)
        precondition(rules.saveArguments(owner: "owner") == ["set-busy-sources", "--owner", "owner", "--mode", "all", "--include-free",
                                                             "--hours", "1,2,3,4,5@540-1080", "--before", "15", "--after", "30"])
        let copy = try JSONDecoder().decode(BusySelection.self, from: JSONEncoder().encode(rules))
        precondition(copy == rules)
        rules.mode = .off
        precondition(rules.saveArguments(owner: "owner") == ["set-busy-sources", "--owner", "owner", "--mode", "off"])
        // The helper sends an explicit null when every hour is protected.
        let saved = #"{"mode":"all","calendars":[],"includeAllDay":true,"includeFree":true,"hours":null,"before":0,"after":0}"#
        let allHours = try JSONDecoder().decode(BusySelection.self, from: Data(saved.utf8))
        precondition(allHours == BusySelection(mode: .all, includeAllDay: true, includeFree: true))
        var hours = ProtectedHours()
        hours.set(7, true)
        hours.set(1, false)
        precondition(hours.days == [2, 3, 4, 5, 7] && hours.valid && !hours.overnight)
        hours.end = hours.start
        precondition(!hours.valid)
        precondition(ProtectedHours.ordered(firstWeekday: 1) == [7, 1, 2, 3, 4, 5, 6])
        precondition(ProtectedHours.ordered(firstWeekday: 2) == [1, 2, 3, 4, 5, 6, 7])
        event.isAllDay = false
        precondition(!BusySelection().includes(event))
        print("Verified timed, all-day and bridge events in both availability modes.")
    }
}
