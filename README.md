# Outlook Calendar Bridge

See your Microsoft 365 work or school calendar in Apple Calendar on your Mac. The bridge adds a calendar called **Outlook (On My Mac)** and keeps it up to date while the app is running.

**[Download for Mac (.dmg)](https://github.com/Mreiffy/outlook-calendar-bridge/releases/download/v0.5.0/Outlook-Calendar-Bridge.dmg)** · macOS 14 or later · Apple silicon and Intel

To see the same Outlook events on your phone, [connect Apple Calendar on iPhone](#connect-apple-calendar-on-iphone).

## Connect your calendar

1. Open the download and drag **Outlook Calendar Bridge** onto **Applications** in the same window. Open the app from Applications. The disk image includes a **Start Here** guide.
2. Enter your primary work email and click **Connect Outlook**. The bridge sets up Microsoft’s sign-in components automatically. In your browser, Microsoft calls the app **Microsoft Graph Command Line Tools** and lists **Microsoft Corporation** as the publisher. Sign in with the same work account. The initial connection reads your calendar.
3. When macOS asks about Calendars, choose **Allow Full Access** so the bridge can update its own local calendar. When **View-only sync is on** appears, click **Open Apple Calendar**. Look for **Outlook (On My Mac)** in the sidebar. Choose **View → Show Calendar List** if the sidebar is hidden.

**If macOS cannot verify the developer**, this preview still awaits Apple notarization. After trying to open it from Applications, choose **System Settings → Privacy & Security → Open Anyway** if you trust the download. Your IT team may manage this setting on a work Mac. [Apple’s opening instructions](https://support.apple.com/en-us/102445)

**If Microsoft shows Approval required**, expand **Microsoft asking for admin approval?** in the bridge. Click **Copy justification**, paste it in Microsoft’s form and select **Request approval**. When Microsoft reports that admin approval is required, the bridge opens the instructions and remembers the work email and requested permission on this Mac. After your administrator approves access, return to the bridge and use the button named in the instructions. Viewing and two-way editing have separate permissions.

The calendar icon in the Mac menu bar shows the last successful sync. Use **Sync Now** there for an immediate refresh. The bridge checks every five minutes while running and keeps working when you close its window. If the bridge shows **Open at Login**, click it to enable background sync after restarting your Mac.

## Connect Apple Calendar on iPhone

**To show the bridge calendar on iPhone**, open **iPhone Calendar…** in the Mac app. Choose **Busy times only** or **Event details**, then **Save**. Choose the information your organization allows in iCloud. The option starts off.

- **Busy times only** shows occupied Outlook time as **Busy**. Appointments marked free are omitted.
- **Event details** includes titles, times and locations. Private, personal and confidential events keep their details hidden. Both modes omit guests, notes and Outlook links.
- On the iPhone, enable iCloud Calendar for the same Apple Account as your Mac. In **Calendar → Calendars → Add Calendar → Add Calendar**, create a new private calendar under **iCloud** using the exact setup name shown by the bridge. [Apple’s iCloud Calendar guide](https://support.apple.com/guide/icloud/set-up-calendar-mme4d73a8727/icloud)
- The bridge puts one five-minute, guest-free test appointment in that calendar. Open the **Bridge check** appointment on your iPhone, change its title to **Ready**, and tap **Done**. When that edit reaches the Mac, the bridge removes the test and starts copying work events. If an earlier preview’s **Outlook (iPhone)** calendar is already visible on your phone, the **Test the existing Outlook (iPhone) calendar instead** button runs the same check there.

The Mac updates the iCloud copy while the bridge is running. The count in the app measures copies read back on the Mac. Use Outlook for edits and invitations from the phone. You can hide the phone calendar in the Mac sidebar if you already display **Outlook (On My Mac)**. **Off → Save** removes the copies managed in the current calendar. After replacing a failed destination, **Remove Previous Bridge Copies…** can clean up the older calendar separately.

**If Calendar says access is not permitted**, dismiss the alert. iCloud can reject a calendar after Apple Calendar has cached it on the Mac. Create the private calendar from the iPhone as described above. If iCloud also denies creation on the phone, check the Apple Account shown in iCloud settings and resolve its calendar access with Apple or your organization's administrator.

**To connect iPhone directly to Microsoft 365**, use the steps below. This also supports editing work events on the phone and works while your Mac is asleep.

1. On your iPhone, open **Settings → Apps → Calendar → Calendar Accounts**.
2. If your work account is listed, tap it and turn on **Calendars**. If it is missing, tap **Add Account → Microsoft Exchange**, enter your work email, and choose **Sign In**. Turn on **Calendars** and tap **Save**. For a new account, you can leave the other services off.
3. Open **Calendar → Calendars** and select the calendar under your work account. Look for an upcoming meeting you can see in Outlook to confirm the connection.

For appointments you create on iPhone, choose your work calendar in the event’s **Calendar** field to save them to Outlook. Appointments you create in **Outlook (On My Mac)** reach your phone once two-way sync writes them back to Outlook.

If Microsoft blocks sign-in or asks for admin approval, ask your IT team whether Apple Calendar on iPhone is allowed for your account. The Mac bridge has its own Microsoft permissions. [Apple’s Exchange setup guide](https://support.apple.com/en-us/105128)

If your organization allows calendar publishing, you can also subscribe to an Outlook ICS link. In Outlook on the web, choose **Settings → Calendar → Shared calendars → Publish a calendar** and pick the detail level before publishing. On iPhone, use **Calendar → Calendars → Add Calendar → Add Subscription Calendar** and paste the ICS link. Anyone with that link can read the details you publish. The old bridge address starting with `127.0.0.1` works only on the computer hosting it. [Microsoft’s calendar sharing guide](https://support.microsoft.com/en-us/outlook/share-your-calendar-in-outlook-on-the-web)

## If your calendar is empty

Choose **Test My Connection** in the app or its menu-bar icon. It checks Microsoft sign-in, Apple Calendar permission and the events that reached your Mac. In view-only mode it compares the current Outlook download with the local calendar and tells you when Outlook returned zero events.

With two-way sync enabled, the test briefly creates one five-minute appointment two days in the past. It marks it free, turns off the Outlook reminder and adds no guests. It edits the appointment in each calendar, reads the changes back from the other calendar and checks that both copies are gone. If a connection drops, the bridge remembers the appointment and retries cleanup on the next sync. If someone adds a guest, the bridge asks you to review the appointment.

- **Apple Calendar access was denied.** In the bridge, click **Open Calendar Privacy Settings**, allow full Calendar access for Outlook Calendar Bridge, then click **Enable Calendar Sync** or **Sync Now**.
- **The bridge asks for an On My Mac calendar.** Open Apple Calendar and choose **File → New Calendar → On My Mac**. Return to the bridge and click **Enable Calendar Sync**.
- **The bridge shows a successful sync.** Look at the event in your primary Outlook calendar, check that its date falls between 30 days ago and 365 days ahead, and make sure **Outlook (On My Mac)** is checked in the Apple Calendar sidebar.

## Edit from Apple Calendar (optional preview)

Viewing events is the default and has been verified with a live Microsoft 365 calendar. Two-way sync has passed automated tests for edits, conflicts and invitation responses. Live write verification is pending.

Click **Enable Two-Way Sync** in the bridge and sign in with the same account. Your organization may ask for separate approval for calendar write access. The bridge’s **Copy justification** button provides the wording for that request. After approval, click **Enable Two-Way Sync** again.

| What you want to do | Where to do it |
| --- | --- |
| Create or edit a personal work appointment | Choose **Outlook (On My Mac)** as its calendar in Apple Calendar. The bridge syncs the title, location, times, all-day dates and supported free/busy settings. |
| Delete a personal work appointment | Delete it from the bridge calendar. Two-way sync also deletes it from Outlook. |
| Update a meeting you organize | Edit the meeting in Apple Calendar, then use **Review Changes** in the bridge to confirm the update to attendees. |
| Accept, tentatively accept or decline an invitation | Open **Meetings and Invitations** in the bridge and choose your response. |
| Change guests, a recurring series or a private event | Use **Open in Outlook**. |
| Resolve an edit made in both apps | **Review Changes** lets you choose which version of the conflicting detail to keep. |

## What the bridge can access

Each person signs in to their own Microsoft account. View-only mode requests delegated `Calendars.ReadBasic`. Two-way mode requests delegated `Calendars.ReadWrite`. Your Microsoft 365 organization controls consent. Apple’s separate Calendar permission lets the app read back and update its dedicated local calendar.

The bridge connects directly to Microsoft. Calendar snapshots and sync settings stay in your Mac user account. Turning on iPhone viewing also saves the selected event fields to your iCloud account. Events marked private, personal or confidential appear as **Private event** with the location hidden in detail views. The last successful copy stays visible if a refresh fails.

<details>
<summary>Build from source</summary>

On macOS, install the Xcode command-line tools and Python with PyInstaller. To build a universal app for Apple silicon and Intel, use a Python.org universal2 installation. [Python for macOS](https://www.python.org/downloads/macos/)

```sh
python3 -m venv .venv
.venv/bin/python -m pip install 'PyInstaller==6.22.3'
BRIDGE_ARCH=universal2 BUILD_PYTHON="$PWD/.venv/bin/python" ./macos/build.sh
python3 -m unittest -v
```

The build creates an app and disk image in `dist/` and checks that the bundled runtime supports the minimum macOS version.

A fresh launch with the `--test-connection` argument opens the same check available in the menu bar. Its local result records the completion time and a status for each step. The result contains no calendar contents.

To distribute an Apple-notarized build, install a **Developer ID Application** certificate and its private key in your signing Mac’s keychain. Apple displays the certificate holder’s name to users. Store your Apple notary credentials in a local `notarytool` keychain profile. Set `DEVELOPER_ID` to the signing identity and `NOTARY_PROFILE` to that profile name when running the build command above. The build submits the app and disk image to Apple, staples the accepted tickets, and checks both with Gatekeeper. [Apple’s Developer ID guide](https://developer.apple.com/support/developer-id/) · [Apple’s notarization guide](https://developer.apple.com/documentation/security/notarizing-macos-software-before-distribution)

The bridge is MIT-licensed. The installer includes the runtime notices. The time zone mapping comes from Unicode CLDR 48. [MIT license](LICENSE) · [Runtime notices](macos/THIRD-PARTY-NOTICES.txt) · [Unicode license](UNICODE-LICENSE.txt)

</details>
