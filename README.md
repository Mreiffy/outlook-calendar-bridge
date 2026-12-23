# Syncalo: show personal time as Busy in work Outlook, from your Mac

Syncalo is a Mac app that shows your iCloud, family and Google calendar events as private Busy time in your Microsoft 365 work calendar. Coworkers see when you’re busy, never why. It also shows your work Outlook calendar in Apple Calendar.

It runs on your Mac and connects directly to Microsoft. There is no Syncalo account and no server in between that holds your calendars.

- **Use any calendar in Apple Calendar.** That includes iCloud, shared family calendars, Google and subscriptions.
- **Choose what counts.** Pick calendars, limit blocking to working hours, and add travel time around appointments.
- **Preview first.** See the exact Busy times before anything reaches your work calendar.
- **Hear about problems.** Get an alert when a work meeting lands on personal time, or when sync stops.

**[Download Syncalo 0.9.0 for Mac (.dmg)](https://github.com/Mreiffy/syncalo/releases/download/v0.9.0/Syncalo.dmg)** · Free preview · macOS 14 or later · Apple silicon and Intel

The app is free and open source. You'll need a work or school Microsoft 365 account. Your organization may require approval. Apple has not notarized this preview, so macOS may ask you to confirm before opening it. [Release notes and checksum](https://github.com/Mreiffy/syncalo/releases/tag/v0.9.0) · [Privacy](PRIVACY.txt) · [Preview terms](TERMS.txt)

To see the same Outlook events on your phone, [connect Apple Calendar on iPhone](#connect-apple-calendar-on-iphone).

## Does Outlook already do this?

Partly. [Outlook on the web can count one Outlook.com or Google account](https://support.microsoft.com/en-us/outlook/show-personal-events-on-your-work-or-school-calendar) toward your work availability, using only that account’s primary calendar. If that covers your personal life, start there. It doesn’t need your Mac.

Use Syncalo for iCloud calendars, shared family calendars or several calendars at once, or to choose hours, travel time and which events count.

## Upgrade from Calendar Bridge

**Calendar Bridge is now called Syncalo.** If this is your first install, skip to [Connect your calendar](#connect-your-calendar).

1. Leave your account connected in Calendar Bridge. Copy **Syncalo.app** from the disk image into Applications and open it.
2. If Calendar Bridge is still running, click **Quit It and Continue**. Syncalo waits until it is the only one syncing.
3. When macOS asks about Calendars, choose **Allow Full Access**. macOS treats Syncalo as a new app. Your account, linked calendars, Busy blocks and settings carry over.
4. Turn on **Open at Login** again if you used it, and allow notifications if you use **Alerts**.
5. Move **Calendar Bridge.app** to the Trash. Keep the calendar in Apple Calendar and leave the data folder in place.

Choose **Test My Connection** to check your calendar.

## Connect your calendar

1. Open the download and drag **Syncalo** onto **Applications** in the same window. Open the app from Applications. The disk image includes a **Start Here** guide.
2. Enter your primary work email and click **Connect Outlook**. Sign in with that same account in your browser. The app downloads the required components on first connection. Microsoft calls the sign-in app **Microsoft Graph Command Line Tools** and lists **Microsoft Corporation** as the publisher.
3. When macOS asks about Calendars, choose **Allow Full Access** so Syncalo can update its own local calendar. When **View-only sync is on** appears, click **Open Apple Calendar**. Look for **Outlook (On My Mac)** in the sidebar. Choose **View → Show Calendar List** if the sidebar is hidden.

**If macOS cannot verify the developer**, the community preview uses an ad hoc signature and has no Apple notarization. After trying to open it from Applications, choose **System Settings → Privacy & Security → Open Anyway** if you trust the download. Your IT team may manage this setting on a work Mac. [Apple’s opening instructions](https://support.apple.com/en-us/102445)

**If Microsoft shows Approval required**, expand **Microsoft asking for admin approval?** in Syncalo. Click **Copy justification**, paste it in Microsoft’s form and select **Request approval**. When Microsoft reports that admin approval is required, Syncalo opens the instructions and remembers the work email and requested permission on this Mac. After your administrator approves access, return to Syncalo and use the button named in the instructions. Viewing and two-way editing have separate permissions.

Open an event in **Outlook (On My Mac)** and click its URL to join the online meeting. When Microsoft supplies only an Outlook link, the URL opens the original appointment in Outlook on the web. The next successful sync updates links on existing events. Private events keep their links hidden.

Apple Calendar copies each event’s Outlook reminder to your Mac and to events mirrored on iPhone. A 15-minute reminder follows the meeting if it moves. Change the reminder or turn it off in Outlook and the next sync updates the existing copies. To receive alerts, allow Calendar notifications on each device.

## Start syncing when you sign in

After connecting, turn on **Open at Login** in Syncalo or from its calendar icon in the Mac menu bar. If macOS needs approval, click **Open Login Items…** and allow Syncalo. Turn the same switch off to stop future automatic launches. Reconnecting or changing availability keeps your choice.

Close the window to keep syncing in the menu bar. **Quit Syncalo** stops sync until you reopen the app or sign in again with Open at Login enabled. Outlook and Apple Calendar can stay closed.

Syncalo checks about once a minute while your Mac is awake and online. It checks again after wake and when you return to Apple Calendar. The menu bar shows the last successful sync and has a **Sync Now** button. Open at Login cannot update Busy blocks or iCloud copies while the Mac is asleep or powered off. [Direct Exchange sync on iPhone](#edit-events-on-iphone-with-exchange) works independently.

## Get alerts

Turn on **Alerts** in Syncalo and allow notifications when macOS asks. You get one when:

- a new work meeting overlaps personal time. Existing overlaps are listed without an alert.
- sync has failed for two hours while the Mac was awake, or for a day across shorter sessions.
- Microsoft needs you to sign in again, or Syncalo loses access to Apple Calendar.

Each interruption produces one alert. The menu bar icon also changes until it is resolved.

## Manage your account

- **Account → Reset Sync** requests a fresh Outlook view while keeping your sign-in, event links and Busy blocks. Most view-only refreshes download just the changes. A new day, recurring series edit or incomplete response can require a full read.
- **Turn Off Two-Way Editing** keeps availability sharing independent. Resolve unsynced changes first.
- **Disconnect** stops new writes and removes tracked upcoming Busy blocks, managed iCloud copies and unchanged linked Mac copies. Leave the Mac online until the email field reappears. Sign in again to switch accounts. Only one account is active at a time.
- If access is lost, **Forget Locally** removes Syncalo’s account records and leaves existing calendar entries for manual review. Check the [privacy notice](PRIVACY.txt) before uninstalling.
- Open **Privacy, terms and updates** to check for releases. You can turn on daily GitHub checks. You choose when to download and install updates.

## Show personal time as Busy in Outlook

In the Mac app, open **Outlook Availability…** and choose **All calendars** or **Choose calendars**. Click **Preview** to see how many Busy blocks Outlook would receive and when the next ones start. Click **Save** to begin. Preview reads both calendars and changes neither. This option starts off. Microsoft may ask you or your administrator to approve delegated calendar write access. You can use availability sharing with regular two-way editing turned off.

For the year ahead, Syncalo reserves each occupied stretch as a private appointment called **Busy** on your primary Outlook calendar. Coworkers checking Scheduling Assistant see the reserved time. Each appointment contains the start and end times, with reminders off. Personal titles, invitees, notes, links, locations and calendar names stay out of Outlook.

### Choose what gets blocked

| Rule | What it does |
| --- | --- |
| **Protect only certain hours** | Blocks time on the weekdays and hours you pick, in your Mac’s time zone. Evenings and weekends stay out of Outlook. Windows can run past midnight. |
| **Travel time** | Adds up to two hours before and after each timed event. |
| **Include all-day events** | Counts holidays, vacations and other all-day entries. |
| **Include timed events marked Free** | Counts timed events whose Apple Calendar availability is Free. Calendars stored On My Mac can’t record Free, so their timed events always count. |

Both switches are off for new setups. If you already share availability, they stay on until you change them. Invitations you declined never block time. **All calendars** includes new calendars and subscriptions. To skip a particular calendar, use **Choose calendars**.

**Seeing long Busy blocks?** Turn off **Include all-day events** and click **Save**. Leave Syncalo running while it removes upcoming Busy time that came only from all-day entries. Overlapping timed appointments stay covered. This also excludes all-day vacations. The switch uses Apple Calendar’s **all-day** setting, so timed events still count even if they last overnight.

Overlapping Apple events share one block. Syncalo skips its own calendar copies, recognizes existing Outlook meetings, and fills only time that Outlook does not already show as Busy or Out of Office. Moves and cancellations update availability on the next sync while the Mac is awake and Syncalo is running. Choose **Off → Save** to remove its upcoming blocks. Outlook appointments you repurpose or invite people to are left for you to review.

The app and menu bar show how many Busy blocks Outlook has verified. The first sync can take several minutes for a large calendar. Leave the app running while it works. If an Apple calendar disappears during a refresh, Syncalo checks again before removing its blocks. If a calendar you chose is unavailable, reconnect it or save a new selection in **Outlook Availability…**.

### When work lands on personal time

A Busy block can’t stop an organizer from inviting you anyway. If a work meeting in the next 30 days overlaps a personal event, **Review Overlaps…** lists both by name with a link to the meeting in Outlook. The names are matched on your Mac and are never uploaded or saved by this list. All-day events are left out.

### Move to a new Mac

Use **Account → Disconnect** on the old Mac to remove its blocks. If that Mac is gone, connect the same account on the new one and turn on Outlook Availability. When Outlook still holds Busy blocks from the earlier setup, the sheet offers **Take Over**. The new Mac then updates or removes them with the rest. Blocks created before version 0.8.0 can’t be recognized this way and need to be deleted in Outlook.

Run Syncalo on one Mac at a time. A Mac still running Calendar Bridge counts too. A takeover removes blocks that match nothing in the new Mac’s calendars, even if another Mac still wants them.

### More about these blocks

Syncalo hides these Outlook blocks from its own Mac and iCloud copies. If a device displays both your personal calendar and the Outlook account directly, that device can show the original event and Outlook’s private Busy block side by side.

## Connect Apple Calendar on iPhone

Before setting up a new iCloud copy, open **Calendar** on your iPhone and look for a work meeting by name. If your existing calendar already shows your Outlook meetings, leave **Copy to iCloud** set to **Off** in the Mac app.

If you need a copy on your iPhone, open **iPhone Calendar…** in the Mac app. Choose what your organization allows you to keep in iCloud, then click **Save**.

- **Busy times only** displays occupied Outlook time and its reminder as **Busy**.
- **Event details** includes titles, times and locations. Private, personal and confidential items keep their details hidden. Both options omit guests, notes and Outlook links.

1. On your iPhone, use the same Apple Account as your Mac. In **Calendar → Calendars → Add Calendar → Add Calendar**, create a private calendar under **iCloud** with the exact name shown by Syncalo.
2. When the **Syncalo check** event appears on your iPhone, rename it **Ready** on the phone and tap **Done**. Syncalo removes the test when the edit reaches your Mac.
3. In Syncalo, choose **Open Calendar on Mac**. In **View → Show Calendar List**, keep **Outlook (On My Mac)** checked and uncheck the new iCloud calendar. If **Outlook (iPhone)** from an earlier version is listed, uncheck it on the Mac too. On your iPhone, select the new iCloud calendar if it’s how you’ll see your work meetings.
4. Return to Syncalo and click **Confirm Mac View and Sync**. Work events begin copying after this step. To check delivery, open a known Outlook appointment on your iPhone and look at its **Calendar** field.

If iCloud says **Access is not permitted** for **Outlook (iPhone)** on the Mac, dismiss the alert. Syncalo preserves the earlier calendar and moves unfinished setup to the calendar named in **iPhone Calendar…**. If that calendar is already on your iPhone, select it and look for the new **Syncalo check** event. If you still need to create it and iCloud refuses on the phone, check that iCloud Calendar is enabled for the same Apple Account on both devices. [Apple’s iCloud Calendar setup guide](https://support.apple.com/guide/icloud/set-up-calendar-mme4d73a8727/icloud)

Keep the Mac app running to refresh this view. The busy-only option has been verified with Microsoft 365 and a physical iPhone. Use Outlook for edits and invitations from the phone. Choosing **Off → Save** removes Syncalo’s copies from the current calendar. After switching calendars, **Remove Previous Syncalo Copies…** lets you clean up the old copies separately.

### If an appointment appears two or three times

On your **iPhone**, if **Busy** appears beside a titled meeting, tap each event and check its **Calendar** field. The titled meeting’s **Alert** field shows its reminder time. Open **Calendar → Calendars**, leave the calendar with the titles checked, uncheck the calendar that supplied **Busy**, and tap **Done**. The Mac app shows the Syncalo calendar’s exact name under **iPhone Calendar…**. If Syncalo is your only source of work events, keep its calendar checked. [Apple’s guide to duplicate calendars](https://support.apple.com/en-us/102180)

On your **Mac**, open Apple Calendar and choose **View → Show Calendar List**. Keep **Outlook (On My Mac)** checked so meeting titles stay visible. Under **iCloud**, uncheck the calendar named in Syncalo’s **iPhone Calendar…** panel. If an older **Outlook (iPhone)** calendar is listed there, uncheck it too.

Hiding a calendar changes the view on that device. Syncalo continues syncing its existing events and reminder settings. [Apple’s guide to showing and hiding calendars](https://support.apple.com/guide/calendar/icl1006/mac)

### Edit events on iPhone with Exchange

**Outlook (On My Mac)** lives on your Mac. To edit work events and respond to invitations from your iPhone, connect Apple Calendar directly to Microsoft 365. This works while your Mac is asleep.

1. On your iPhone, open **Settings → Apps → Calendar → Calendar Accounts**.
2. If your work account is listed, tap it and turn on **Calendars**. If it is missing, tap **Add Account → Microsoft Exchange**, enter your work email, and choose **Sign In**. Turn on **Calendars** and tap **Save**. For a new account, you can leave the other services off.
3. Open **Calendar → Calendars** and select the calendar under your work account. Look for an upcoming meeting you can see in Outlook to confirm the connection.

For appointments you create on iPhone, choose your work calendar in the event’s **Calendar** field to save them to Outlook. Appointments you create in **Outlook (On My Mac)** reach your phone once two-way sync writes them back to Outlook.

If Microsoft blocks sign-in or asks for admin approval, ask your IT team whether Apple Calendar on iPhone is allowed for your account. Syncalo has its own Microsoft permissions. [Apple’s Exchange setup guide](https://support.apple.com/en-us/105128)

### Subscribe on iPhone for a read-only view

1. If your organization allows calendar publishing, open Outlook on the web and go to **Settings → Calendar → Shared calendars → Publish a calendar**. Choose your calendar and the amount of detail to share, select **Publish**, and copy the **ICS** link. Anyone with that link can read the details you publish. [Microsoft’s calendar sharing guide](https://support.microsoft.com/en-us/outlook/share-your-calendar-in-outlook-on-the-web)
2. On your iPhone, open **Calendar → Calendars → Add Calendar → Add Subscription Calendar**. Paste the ICS link and follow the prompts. Apple Calendar refreshes the subscription periodically. An address from an early version containing `127.0.0.1` works only on the Mac that hosts it. [Apple’s subscription guide](https://support.apple.com/en-us/102301)

## If your calendar is empty

After connecting Outlook, choose **Test My Connection** in the app or its menu-bar icon. It checks Microsoft sign-in, Apple Calendar permission and the events that reached your Mac. In view-only mode it compares the current Outlook download with the local calendar and tells you when Outlook returned zero events. If Outlook availability is on, it also syncs and checks your private Busy blocks.

With two-way sync enabled, the test briefly creates one five-minute appointment two days in the past. It marks it free, turns off the Outlook reminder and adds no guests. It edits the appointment in each calendar, reads the changes back from the other calendar and checks that both copies are gone. If a connection drops, Syncalo remembers the appointment and retries cleanup on the next sync. If someone adds a guest, Syncalo asks you to review the appointment.

- **Apple Calendar access was denied.** In Syncalo, click **Open Calendar Privacy Settings**, allow full Calendar access for Syncalo, then click **Enable Calendar Sync** or **Sync Now**.
- **Syncalo asks for an On My Mac calendar.** Open Apple Calendar and choose **File → New Calendar → On My Mac**. Return to Syncalo and click **Enable Calendar Sync**.
- **Syncalo shows a successful sync.** Look at the event in your primary Outlook calendar, check that its date falls between 30 days ago and 365 days ahead, and make sure **Outlook (On My Mac)** is checked in the Apple Calendar sidebar.

## Edit from Apple Calendar (optional preview)

Viewing events is the default and has been verified with a live Microsoft 365 calendar. Two-way sync has passed automated tests for edits, conflicts and invitation responses. Live write verification is pending.

Click **Enable Two-Way Sync** in Syncalo and sign in with the same account. Your organization may ask for separate approval for calendar write access. Syncalo’s **Copy justification** button provides the wording for that request. After approval, click **Enable Two-Way Sync** again.

| What you want to do | Where to do it |
| --- | --- |
| Create or edit a personal work appointment | Choose **Outlook (On My Mac)** as its calendar in Apple Calendar. Syncalo syncs the title, location, times, all-day dates and supported free/busy settings. |
| Delete a personal work appointment | Delete it from **Outlook (On My Mac)**. Two-way sync also deletes it from Outlook. |
| Update a meeting you organize | Edit the meeting in Apple Calendar, then use **Review Changes** in Syncalo to confirm the update to attendees. |
| Accept, tentatively accept or decline an invitation | Open **Meetings and Invitations** in Syncalo and choose your response. |
| Change guests, a recurring series or a private event | Use **Open in Outlook**. |
| Resolve an edit made in both apps | **Review Changes** lets you choose which version of the conflicting detail to keep. |

## What Syncalo can access

Each person signs in to their own Microsoft account. Viewing uses delegated `Calendars.ReadBasic`. Outlook availability and two-way editing each use delegated `Calendars.ReadWrite`. Your Microsoft 365 organization controls consent. Apple’s Calendar permission also lets Syncalo read the calendars you select for availability.

Syncalo connects directly to Microsoft. Calendar snapshots and sync settings stay in your Mac user account. Turning on iPhone mirroring also copies the selected event fields into your iCloud account. In detail views, private, personal and confidential events appear as **Private event** with the location hidden. The last successful copy stays visible if a refresh fails.

<details>
<summary>Build from source</summary>

On macOS, install the Xcode command-line tools and Python with PyInstaller. To build a universal app for Apple silicon and Intel, use a Python.org universal2 installation. [Python for macOS](https://www.python.org/downloads/macos/)

```sh
python3 -m venv .venv
.venv/bin/python -m pip install 'PyInstaller==6.22.3'
BRIDGE_ARCH=universal2 BUILD_PYTHON="$PWD/.venv/bin/python" ./macos/build.sh
BUILD_PYTHON="$PWD/.venv/bin/python" ./macos/test.sh
```

The build creates an app and disk image in `dist/` and checks that the bundled runtime supports the minimum macOS version. The default `community` build matches the download above. The test script skips the PowerShell fixtures unless Syncalo's Microsoft tools are installed or you set `BRIDGE_PWSH` and `BRIDGE_GRAPH_MODULE` to their paths.

Developers testing a separate Microsoft Entra registration can use `BRIDGE_EDITION=registered` and set `BRIDGE_CLIENT_ID` to the public application ID. Configure an iOS/macOS public client for work or school accounts with bundle ID `app.syncalo.mac` and redirect URI `msauth.app.syncalo.mac://auth`. It uses delegated calendar permissions and `offline_access` for refresh. Never embed a client secret. This optional sign-in path needs testing with your own registration.

A fresh launch with the `--test-connection` argument opens the same check available in the menu bar. Its local result records the completion time, Open at Login status and a status for each step. The result contains no calendar contents.

To distribute an Apple-notarized build, install a **Developer ID Application** certificate and its private key in your signing Mac’s keychain. Apple displays the certificate holder’s name to users. Store your Apple notary credentials in a local `notarytool` keychain profile. Set `DEVELOPER_ID` to the signing identity and `NOTARY_PROFILE` to that profile name when running the build command above. The build submits the app and disk image to Apple, staples the accepted tickets, and checks both with Gatekeeper. [Apple’s Developer ID guide](https://developer.apple.com/support/developer-id/) · [Apple’s notarization guide](https://developer.apple.com/documentation/security/notarizing-macos-software-before-distribution)

The optional `commercial` build configuration adds signed Sparkle updates to a registered build. It requires the signing and notarization setup above, the public HTTPS appcast URL in `BRIDGE_UPDATE_FEED` and the Sparkle Ed25519 public key in `BRIDGE_UPDATE_PUBLIC_KEY`. It stages the update locally in `dist/updates/`. Test signing and upgrading separately before distributing your own build.

Syncalo is MIT-licensed. Keep the included notices. The installer includes the runtime notices. The time zone mapping comes from Unicode CLDR 48. [MIT license](LICENSE) · [Runtime notices](macos/THIRD-PARTY-NOTICES.txt) · [Unicode license](UNICODE-LICENSE.txt)

</details>
