import EventKit
import Foundation

@main
struct PhoneCalendarCheck {
    static func main() throws {
        let day = Date(timeIntervalSince1970: 2_000_000_000)
        let interval = DateInterval(start: day, duration: 395 * 86_400)
        let shifted = DateInterval(start: day.addingTimeInterval(60), duration: interval.duration)
        let prior = DateInterval(start: day.addingTimeInterval(-800 * 86_400), duration: interval.duration)
        precondition(calendarQueryWindows([shifted, interval, prior]) ==
                     [prior, DateInterval(start: day, end: shifted.end)])
        let pending = try JSONDecoder().decode(BusyStatus.self, from: Data(
            #"{"blocks":5,"confirmed":2,"pending":0,"protected":0,"refreshed":true}"#.utf8))
        precondition(pending.refreshed == true && !pending.complete && pending.summary == "2 of 5 verified")
        let previousStatus = try JSONDecoder().decode(BusyStatus.self, from: Data(
            #"{"blocks":5,"confirmed":5,"pending":0,"protected":0}"#.utf8))
        precondition(previousStatus.refreshed == nil && previousStatus.complete)
        let key = String(repeating: "a", count: 64)
        let free = String(repeating: "b", count: 64)
        let snapshot = try JSONDecoder().decode(OutlookSnapshot.self, from: Data("""
        {"accountKey":"sample","windowStart":"2026-12-01T00:00:00Z","windowEnd":"2026-12-31T00:00:00Z",
         "fetchedAt":"2026-12-01T01:00:00Z","events":[
          {"uid":"\(key)","title":"Sample roadmap","location":"Sample room","start":"20261204","end":"20261204",
           "allDay":true,"free":false,"reminder":{"minutesBeforeStart":15},"link":"https://example.org/meeting","meeting":true},
          {"uid":"\(free)","title":"Sample free time","start":"20261205T100000Z","end":"20261205T103000Z","allDay":false,"free":true}]}
        """.utf8))
        let state = PhoneCalendarState(account: "sample", mode: .details)
        let restored = try JSONDecoder().decode(PhoneCalendarState.self, from: JSONEncoder().encode(state))
        precondition(restored.namespace == state.namespace)
        let details = try PhoneProjection(snapshot, mode: .details, namespace: state.namespace)
        let busy = try PhoneProjection(snapshot, mode: .busy, namespace: restored.namespace)
        let off = try PhoneProjection(nil, mode: .off, namespace: restored.namespace)
        precondition(details.rows.count == 2 && busy.rows.count == 1 && off.rows.isEmpty)
        guard let (id, fields) = busy.rows.first else { fatalError("Missing busy appointment") }
        precondition(fields.title == "Busy" && fields.location == nil && fields.allDay)
        precondition(fields.start == "20261204" && fields.end == "20261205")
        precondition(details.rows[id]?.title == "Sample roadmap" && details.rows[id]?.location == "Sample room")
        let fifteen = OutlookReminder(minutesBeforeStart: 15)
        precondition(fields.reminder == fifteen && details.rows[id]?.reminder == fifteen)
        precondition(snapshot.events[1].reminder == nil)
        let store = EKEventStore()
        let event = EKEvent(eventStore: store)
        event.startDate = Date(timeIntervalSince1970: 2_000_000_000)
        event.endDate = event.startDate.addingTimeInterval(3600)
        event.alarms = [EKAlarm(absoluteDate: event.startDate)]
        precondition(OutlookReminder(alarms: event.alarms) == nil)
        for minutes: UInt32 in [15, 15, 10, 30, 0, 1440] {
            let reminder = OutlookReminder(minutesBeforeStart: minutes)
            reminder.apply(to: event)
            precondition(event.alarms?.count == 1 && event.alarms?.first?.absoluteDate == nil)
            precondition(event.alarms?.first?.relativeOffset == -TimeInterval(minutes) * 60)
            precondition(OutlookReminder(alarms: event.alarms) == reminder)
        }
        fifteen.apply(to: event)
        event.startDate = event.startDate.addingTimeInterval(1800)
        precondition(event.alarms?.first?.relativeOffset == -900)
        snapshot.events[1].reminder?.apply(to: event)
        precondition(OutlookReminder(alarms: event.alarms) == fifteen)
        let disabled = try JSONDecoder().decode(OutlookReminder.self, from: Data(#"{"minutesBeforeStart":null}"#.utf8))
        disabled.apply(to: event)
        precondition(OutlookReminder(alarms: event.alarms) == disabled && !event.hasAlarms)
        func withReminder(_ setting: OutlookReminder?) -> CalendarFields {
            CalendarFields(title: fields.title, location: fields.location, start: fields.start, end: fields.end,
                           allDay: fields.allDay, free: fields.free, reminder: setting)
        }
        precondition(!fields.matches(withReminder(disabled)))
        precondition(!fields.matches(withReminder(OutlookReminder(minutesBeforeStart: 10))))
        precondition(fields.matches(withReminder(nil)))
        precondition(!withReminder(nil).matches(fields))
        precondition(![key, free].contains(id))
        let marker = busy.marker(for: id)
        precondition(PhoneProjection.key(marker, namespace: state.namespace) == id)
        precondition(PhoneProjection.key(marker, namespace: UUID()) == nil)
        precondition(PhoneProjection.key(URL(string: "https://example.org/personal"), namespace: state.namespace) == nil)
        let nextAccount = try PhoneProjection(snapshot, mode: .details, namespace: UUID())
        precondition(Set(nextAccount.rows.keys).isDisjoint(with: details.rows.keys))
        let encoded = String(decoding: try JSONEncoder().encode(busy.rows), as: UTF8.self)
        for privateValue in ["roadmap", "Sample", "example.org", "meeting", key, free] {
            precondition(!encoded.contains(privateValue))
        }
        var old = state
        old.lastVerified = Date()
        old.needsUpdate = false
        old.calendarID = "mac-cached-calendar"
        old.sourceID = "icloud"
        old.items = ["sample-marker": "sample-copy"]
        var v9 = try JSONSerialization.jsonObject(with: JSONEncoder().encode(old)) as! [String: Any]
        for key in ["deviceConfirmedAt", "displayTitle", "pairing", "previous"] { v9.removeValue(forKey: key) }
        let legacy = try JSONDecoder().decode(PhoneCalendarState.self, from: JSONSerialization.data(withJSONObject: v9))
        precondition(legacy.awaitingDevice && legacy.setupName == old.setupName)
        precondition(PreviousPhoneDestination(legacy)?.items == old.items)
        var legacyTest = PhonePairing(calendarID: "mac-cached-calendar", sourceID: "icloud")
        legacyTest.submitted = true
        var stuck = legacy
        stuck.pairing = legacyTest
        precondition(stuck.archiveUnconfirmedCalendar())
        precondition(stuck.awaitingDevice && stuck.calendarID == nil && stuck.pairing == nil)
        precondition(stuck.sourceID == old.sourceID && stuck.namespace == old.namespace && stuck.items.isEmpty)
        let savedRepair = try JSONDecoder().decode(PhoneCalendarState.self, from: JSONEncoder().encode(stuck))
        precondition(savedRepair.previous?.first?.items == old.items && savedRepair.previous?.first?.pendingTest?.token == legacyTest.token)
        precondition(!stuck.archiveUnconfirmedCalendar() && stuck.previous?.count == 1)
        var newerTest = legacy
        newerTest.pairing = PhonePairing(calendarID: "from-phone", sourceID: "icloud")
        precondition(newerTest.archiveUnconfirmedCalendar() && newerTest.pairing?.calendarID == "from-phone")
        precondition(newerTest.previous?.first?.pendingTest == nil)
        var accepted = legacy
        legacyTest.confirmed = Date()
        accepted.pairing = legacyTest
        precondition(!accepted.archiveUnconfirmedCalendar() && accepted.pairing?.confirmed != nil)
        accepted.deviceConfirmedAt = Date()
        precondition(!accepted.archiveUnconfirmedCalendar() && accepted.calendarID == old.calendarID)
        // Existing, previously mirrored calendars keep syncing after an upgrade.
        precondition(!accepted.awaitingMacView)
        var firstCopy = PhoneCalendarState(account: "sample", mode: .busy)
        firstCopy.calendarID = "new-phone-calendar"
        firstCopy.deviceConfirmedAt = Date()
        precondition(firstCopy.awaitingMacView)
        firstCopy.macViewCalendarID = "previous-calendar"
        precondition(firstCopy.awaitingMacView)
        let relaunched = try JSONDecoder().decode(PhoneCalendarState.self, from: JSONEncoder().encode(firstCopy))
        precondition(relaunched.awaitingMacView)
        firstCopy.macViewCalendarID = firstCopy.calendarID
        precondition(!firstCopy.awaitingMacView)
        firstCopy.calendarID = "replacement-calendar"
        precondition(firstCopy.awaitingMacView)
        var check = PhonePairing(calendarID: "from-phone", sourceID: "icloud")
        precondition(check.nextStep(observedTitle: nil, retry: false) == .sendTest)
        check.submitted = true
        precondition(check.nextStep(observedTitle: check.title, retry: false) == .wait)
        precondition(check.nextStep(observedTitle: nil, retry: false) == .wait)
        precondition(check.nextStep(observedTitle: nil, retry: true) == .sendTest)
        precondition(check.nextStep(observedTitle: "Ready", retry: false) == .acknowledge)
        check.confirmed = Date()
        let resumed = try JSONDecoder().decode(PhonePairing.self, from: JSONEncoder().encode(check))
        precondition(resumed.nextStep(observedTitle: nil, retry: false) == .finish)
        print("Phone permissions, privacy, legacy migration, server rejection, and confirmation checks passed.")
    }
}
