import AppKit
import Foundation
import SwiftUI

/// The helper compares calendars using digests. It never receives or returns a title.
struct BusyOverlap: Decodable, Equatable {
    let start: Int
    let end: Int
    let local: String
    let work: String

    var id: String { "\(work.prefix(20))/\(local.prefix(20))/\(start)" }
}

/// One double booking, with names filled in on this Mac.
struct WorkOverlap: Identifiable, Equatable {
    let id: String
    let start: Date
    let end: Date
    let work: String
    let personal: String
    let link: String?

    init(_ overlap: BusyOverlap, work row: OutlookSnapshot.Event?, personal title: String?) {
        id = overlap.id
        start = Date(timeIntervalSince1970: TimeInterval(overlap.start))
        end = Date(timeIntervalSince1970: TimeInterval(overlap.end))
        work = row?.title ?? "A work meeting"
        personal = title.flatMap { $0.isEmpty ? nil : $0 } ?? "a personal event"
        link = row?.link
    }

    var sentence: String {
        "\(work) overlaps \(personal), \(start.formatted(date: .abbreviated, time: .shortened))."
    }
}

@MainActor
extension CalendarMirror {
    func describe(_ overlaps: [BusyOverlap]) -> [WorkOverlap] {
        guard !overlaps.isEmpty else { return [] }
        let rows = (try? latestSnapshot().events) ?? []
        let work = Dictionary(rows.map { ($0.uid, $0) }, uniquingKeysWith: { first, _ in first })
        return overlaps.map { WorkOverlap($0, work: work[$0.work], personal: personalTitles[$0.local]) }
    }
}

struct OverlapView: View {
    let overlaps: [WorkOverlap]
    @Environment(\.dismiss) private var dismiss

    var body: some View {
        VStack(alignment: .leading, spacing: 14) {
            Label("Work booked over personal time", systemImage: "calendar.badge.exclamationmark").font(.title2.bold())
            Text("These meetings in the next 30 days overlap your personal calendar. Reply or suggest a new time in Outlook.")
                .fixedSize(horizontal: false, vertical: true)
            if overlaps.isEmpty {
                Label("Nothing overlaps now.", systemImage: "checkmark.circle")
            } else {
                List(overlaps) { overlap in
                    HStack(alignment: .top) {
                        VStack(alignment: .leading, spacing: 3) {
                            Text(verbatim: overlap.work).font(.headline)
                            Text(verbatim: "Overlaps " + overlap.personal)
                            Text(overlap.start.formatted(date: .abbreviated, time: .shortened) + " to "
                                 + overlap.end.formatted(date: .omitted, time: .shortened))
                                .font(.callout).foregroundStyle(.secondary)
                        }
                        Spacer()
                        if let url = MacEventURL.outlook(overlap.link) {
                            Button("Open in Outlook") { NSWorkspace.shared.open(url) }
                        }
                    }
                    .padding(.vertical, 4)
                }.frame(height: 260)
            }
            Text("Event names stay on this Mac. All-day events are left out.")
                .font(.callout).foregroundStyle(.secondary)
            HStack { Spacer(); Button("Done") { dismiss() }.keyboardShortcut(.cancelAction) }
        }
        .padding(22).frame(width: 500)
    }
}
