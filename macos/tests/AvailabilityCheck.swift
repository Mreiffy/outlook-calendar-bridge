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
        event.availability = .free
        for mode in [BusyMode.all, .selected] {
            let ids = mode == .selected ? ["sample"] : []
            var selection = BusySelection(mode: mode, calendars: ids)
            let args = ["set-busy-sources", "--owner", "owner", "--mode", mode.rawValue]
            let calendars = ids.flatMap { ["--calendar", $0] }
            precondition(selection.saveArguments(owner: "owner") == args + calendars)
            // Same two midnights, different Apple flag. Duration and Free must not decide.
            event.isAllDay = false
            precondition(selection.includes(event))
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
        event.isAllDay = false
        precondition(!BusySelection().includes(event))
        print("Verified timed, all-day and bridge events in both availability modes.")
    }
}
