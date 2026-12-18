# OpenTeams parity status

OpenTeams is an open-source, bring-your-own-server team workspace (`src/core/teams`,
`src/ui/src/teams`, `viewers/teams`). The target is Microsoft Teams user-workflow parity; this is an
early workspace, not an implementation of the Microsoft Teams service or its app platform. No
feature is considered equivalent solely because a control is present.

Historical slice-by-slice implementation logs (slices 1–28 from October 2026) were removed and
remain readable in git history (`git log -- docs/teams/dev/parity.md`). For architecture and API details
see [the teams area](area.md).

## Current coverage

| Area                            | Evidence in the implementation                                                                                                                                                                                                                                                                                                                                                                                    | Remaining work                                                                                                                                                                     |
| ------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Channels and posts              | Yjs posts and live thread panes, shared pinned messages with a pinned bar, personal followed threads, replies, reactions, author-side edit/delete checks                                                                                                                                                                                                                                                          | Teams hierarchy, private/shared channels, membership enforcement, cross-device follows, thread notifications, moderation                                                           |
| Direct and group chats          | 1:1 and group chats with their own documents and rooms, recent-first list, unread, presence, rename, add, remove, leave, the channel composer features, server-admitted members only                                                                                                                                                                                                                              | Hidden directory, chat calls beyond the mesh, per-chat notifications                                                                                                               |
| Search and unread               | Message search, attachment metadata search, per-channel local read markers, @mentions, an Activity feed with read state and in-page notifications (toast, desktop, sound)                                                                                                                                                                                                                                         | Indexed file contents, filters, shared read receipts                                                                                                                               |
| Presence                        | Awareness, typing, Available / Busy / Do not disturb / Be right back / Appear away / Appear offline, reset-after durations, status messages with expiry, automatic Away after a configurable idle time, Busy (in a meeting) while a scheduled meeting is in progress, one status per person across tabs and devices, a chosen status shared across the person's own tabs (legacy `availability` kept on the wire) | Authenticated identity, Outlook calendar and out-of-office status, privacy controls                                                                                                |
| Meetings                        | Prejoin, microphone, camera, screen share, raised hand, mesh WebRTC; a week-view calendar with scheduling, repeats with an end and per-occurrence exceptions, meeting chats, channel meeting cards, .ics export and reminders                                                                                                                                                                                     | Invitations outside the workspace, RSVP, SFU, lobby, host roles, recording, captions, backgrounds and large calls                                                                  |
| File sharing                    | Uploads with cancel/retry and file progress, workbook creation, unique storage names, signed download links                                                                                                                                                                                                                                                                                                       | Permissions, versions, folders, durable local-mode sharing, byte progress and storage cleanup                                                                                      |
| Office content                  | Native Word, Excel and Visio previews; DOM PowerPoint reading view with media; XLSX local editing and channel save copies                                                                                                                                                                                                                                                                                         | PowerPoint presentation playback, coediting, write-back/version conflict handling and fidelity acceptance corpus                                                                   |
| Markdown                        | Safe blocks and flat inline formatting, task lists, pipe tables and relative web links                                                                                                                                                                                                                                                                                                                            | Full CommonMark/GFM, nested structure, reference links and inline precedence                                                                                                       |
| Sites and web apps              | Sandboxed HTML/site previews and shared file/website channel tabs                                                                                                                                                                                                                                                                                                                                                 | App permissions, approved origins, app messaging and authentication                                                                                                                |
| Accounts and administration     | Reference server has an optional shared token, a CORS origin allowlist, and optional accounts (a users table or a pluggable `authenticate`, scrypt-hashed credentials, signed expiring sessions, rate-limited sign-in, session revocation)                                                                                                                                                                        | SSO, password reset and account management, tenant/team/channel ACLs, guests, audit, retention and policy enforcement                                                              |
| Bindings                        | Six lifecycle bindings share `TeamsProps` and the same app                                                                                                                                                                                                                                                                                                                                                        | Framework-by-framework browser acceptance for the new embedding prop                                                                                                               |
| Accessibility and visual parity | Existing Lit controls and token styles                                                                                                                                                                                                                                                                                                                                                                            | Keyboard/focus review, screen-reader acceptance, reference screenshots, native-app comparison (the phone layout has a bottom bar, list and conversation views, 44px touch targets) |

## Next releasable slices

The PowerPoint DOM renderer, element registry and asset-loading pipeline ship
from `ooxml-ui/pptx/dom`. OpenTeams consumes them in reading mode. Presentation
playback and meeting integration remain necessary before the full PowerPoint
adapter slice is achieved.

1. UI parity: match the current Teams shell, Shared/Files commands, Settings
   navigation, typography, spacing and responsive layouts against reference
   screenshots. Keep implemented preferences functional and expose unsupported
   settings honestly. Visual similarity alone does not establish workflow parity.
2. Shared tab permissions: authenticated membership and server enforcement,
   approved web-app origins and a supported app messaging contract.
3. Full PowerPoint adapter: connect shared animation/transition playback,
   presentation controls and meeting participant synchronization. Add thumbnail
   and grid navigation, zoom/pan, accessible presentation controls and annotations.
4. Files workflow: permission-aware storage IDs, progress/cancel/retry, folders,
   version metadata, and save-back contracts. Add coediting only after identity,
   access control and revision handling are enforceable.
5. Authenticated direct/group chats and activity: participant-scoped rooms,
   mentions, notification preferences, read receipts and message-level search.
6. Meetings and enterprise integration: scheduling and invitations, SFU/lobby
   and roles, captions/recording, then SSO/admin/retention/guest policy.

For each slice: record the Microsoft reference workflow, implement in the owning
layer, add protocol/unit coverage and browser acceptance across the six bindings,
and document observable differences. Measure rendering fidelity with real files
and Microsoft-generated reference output, rather than claiming lossless parity.

## Mobile navigation, pinned messages and richer presence

- **Compact shell (below 56em).** The app rail is a bottom navigation bar (icons and short labels,
  safe-area aware). The channel and call lists are a full-screen view; the conversation, files,
  followed threads and drafts fill the width, and the channel header has a back button to the
  list. In compact channels and chats, Back returns keyboard focus to the selected conversation
  in the list. The shell resumes in the conversation of the last selected channel. The modal navigation
  drawer was removed. Composer buttons, the add-tab button, Meet now, channel rows and the message
  toolbar reach `var(--office-touch-target, 44px)` under `pointer: coarse`. Phone landscape uses
  thinner chrome. This is a layout comparison, not pixel parity with the native Teams app.
- **Pinned messages.** `pinMessage` / `unpinMessage` write rows to a per-channel Yjs map
  (`teams:pins:<channel>`); the pinned bar shows the newest pin, a count that expands the list, a
  jump action and Unpin. Any member can pin or unpin: the workspace has no role model, so pinning is
  not an enforced permission. Pins of deleted messages are hidden; the list is capped at 50.
- **Presence.** Statuses are Available, Busy, Do not disturb, Be right back, Appear away and Appear
  offline, with reset-after choices (30 minutes, 1 hour, 2 hours, today, this week) and a status
  message that expires on its own. Available turns into Away after a configurable idle time
  (default 5 minutes, `0` never; pure rules in `ooxml-core/teams` `presence`). Peers receive the
  full `status` and a legacy `availability` (Do not disturb as busy, the rest as away) so older
  clients still render presence. Do not disturb silences every notification (see below). Status is
  advisory and unauthenticated like all presence.
  - **Several tabs or devices.** Each client publishes its own entry, so one person can have an
    idle (Away) tab and an active one. Others see one status per person: the most present client
    wins (Do not disturb, Busy, Available, Be right back, Away, Appear offline, in that order) and
    the status message comes from the winning client (`combinePresence`, order independent).
  - **A status chosen in one tab** reaches the person's other tabs: the controller listens for
    changes to its stored setting (the browser binding is the `storage` event) and re-publishes.
    Idleness stays per tab; the merge above decides what others see.
  - **In a meeting.** While a scheduled meeting the person organises or is invited to is in
    progress, an Available person shows Busy with the activity `meeting` ("Busy · In a meeting").
    A status the person chose always wins, like Away. Idle during a meeting stays Busy (a person in
    a meeting is not at the keyboard) and becomes Away only after it ends. Cancelled meetings and
    cancelled occurrences do not count; repeats and changed occurrences do; back-to-back meetings
    stay one Busy span. A channel meeting counts only for its organiser and listed attendees, not
    for everyone who sees it in their calendar. The controller wakes at the next start or end.
    The wire carries an optional `activity: 'meeting'` beside `status: 'busy'`; older clients
    ignore it and see Busy, and unknown values or other statuses are dropped on receipt. This is
    workspace meetings only, not an Outlook or Exchange calendar.

## Shared file actions keyboard focus

[Microsoft's channel download workflow](https://support.microsoft.com/en-au/teams/files/download-a-file-from-microsoft-teams) also starts in Shared > More actions. In OpenTeams, Copy link and Download keep keyboard focus on the activated button while a request
is pending. The transfer actions are announced as unavailable and reject repeat
activation; Tab can continue to Cancel. If Cancel is focused when the transfer
settles, focus returns to the action that started it, and a copy denied by the
browser still offers a selectable link.
In Shared > New, Escape cancels the idle workbook form and restores focus to New, just like Cancel.

## Thread keyboard navigation

Escape closes a thread when focus is in its header or reply text box, then returns focus to the
thread opener. Unsent draft text stays available when the thread is reopened. Escape dismisses
the mention picker or cancels an active edit first, and does not close the thread during text
composition.

## Workspace search keyboard focus

[Microsoft Teams search](https://support.microsoft.com/en-us/teams/chat/search-for-messages-and-more-in-microsoft-teams)
lets you choose a result to view its message. In OpenTeams, Arrow keys move through the live
results and Enter opens the focused message. If a newer match appears, it does not change which
message has keyboard focus.

## Mentions, activity and notifications

- **@mentions.** Typing `@` in the composer opens a people picker (people who wrote in the
  channel or are online, then `@channel` and `@team`) that filters as you type and is keyboard
  navigable (Up, Down, Enter or Tab, Escape). A mention is stored next to the plain text as a range
  (`mentions: [{ kind, id, name, start, end }]` on the message row), so older clients show the
  message as ordinary text. Ranges are derived from the cleaned text on send and re-validated on
  read. As in Teams, a mention is shown as the person's name without the `@` (highlighted; mentions
  of you and `@channel` / `@team` are emphasised) and the picker inserts the name without the `@`
  too; the `@` stays in the stored text, which keeps the format backward compatible. Because the
  composer is a plain text box, each picked name claims the first matching occurrence in the text
  when the message is stored, so deleting a picked name and typing the same word elsewhere can
  still promote it. Editing a message keeps its mentions. A typed `@Name` that matches a channel
  member counts as a mention too, which differs from Teams. There is no team or
  channel membership model, so `@channel` and `@team` reach the same people and the picker only
  knows people who have written or are online.
- **Activity feed.** Activity is the first item of the app rail (bottom bar on phones) with an
  unread badge. It lists, newest first, mentions of you (including `@channel` / `@team`), replies to
  your messages and to threads you follow, reactions to your messages and pinned-message events,
  with filter pills (All, Unread, Mentions, Replies, Reactions), per-row mark read / unread and Mark
  all as read. Clicking an item opens the channel (or thread) scrolled to the message, which flashes
  once. Live activity arriving above a focused item keeps the keyboard action on the same
  notification. The feed is a pure projection of the shared document (`deriveActivity` in
  `ooxml-core/teams`); nothing is added to Yjs for it except that reactions now store the time they
  were added (older rows without one are not listed). Read state is personal and local to the
  device (a watermark plus per-item overrides), so it does not follow you to another device; a
  first run starts at "now" so existing history is not a wall of unread items. Pins by you and
  your own actions never appear, and there is no per-channel "notify me" setting.
- **Notifications.** New activity is announced while the app is open: a toast with View and
  Dismiss actions when the tab is visible (toasts stack at the top right below the channel header,
  up to three, never over the compose box; on phones they are full-width banners below the
  header), and a browser `Notification` (click focuses the tab and opens the item)
  when the tab is hidden and the person granted permission. An optional two-note chime plays with
  either. Settings > Notifications and activity chooses All activity, Mentions only or Off, the
  sound, and requests the browser permission. Do not disturb suppresses the toast, the desktop
  notification and the sound (the item still lands in Activity); Be right back, Busy and Appear
  away do not. These are in-page notifications: the tab (or an installed PWA window) must be open,
  there is no service worker push, no email and no mobile push, and nothing is announced for
  history that arrives after a long offline period older than your read watermark. Preferences are
  kept per user on the device.

## Chat and Calendar

- **Chat app.** Chat is the second item of the app rail, right after Activity (and sits in the bottom
  bar on phones). The list is recent first, with presence on each person's avatar, the last
  message as a preview, the time and an unread badge (the rail item carries the total). New chat
  picks one person (opens or creates the 1:1 chat, the same chat whoever starts it) or several
  (a group chat with an optional name). The header has Call (the existing pre-join and mesh call,
  keyed to the chat) and People, which renames a group, adds or removes people and leaves; each
  of those writes a centred notice line into the chat ("Dan joined the chat", "Bob left the chat").
  A 1:1 chat cannot be left or grown. The composer, reactions, @mentions (limited to the chat's
  members), pins, threads, files, drafts and Activity work as in a channel because a chat is a
  `ChatStore` channel row. Chats appear in search and the Files view for their members only.
- **Privacy model.** Each chat has its own Yjs document and sync room
  (`chat-<workspace hash>-<chat id>`), so people who are not members never receive its messages.
  The workspace document holds only a directory (who is in which chat, so every client can find its own
  chats) and a roster of everyone who opened the workspace (so New chat can offer people who are
  offline). The client model never opens, reads or writes a chat the person is not in. The reference
  server admits a socket to a chat room only when its user is `true` in the room's
  `teams:chat-members` map, creates a 1:1 room only for the two people its id was derived from and a
  group or meeting room only for the person its id is bound to, never restarts a room that has held
  anything, and closes the sockets of people removed from a chat. Honest limits: with no accounts configured (the default) identity is a claim and anyone holding the
  shared token can claim another person's id (configure accounts to bind ids to credentials, see viewers/teams/server/README.md); the directory (who chats with whom, and group names)
  is visible to every workspace member; attachments sent in a private chat are stored under that chat's room and the reference server serves
  them only to its members (channel files are readable by every signed-in user); local mode (same-browser tabs) cannot enforce anything below the
  client model; a member can add somebody to a chat's room without listing them in the directory, so
  the member list shown is what members declared; people removed from a chat keep what they already synced.
- **Calendar app.** Calendar follows Teams in the rail. The week view switches between work week,
  week and day, has Today and previous / next, lays overlapping meetings side by side and marks
  the current time. New meeting defaults to the next time slot when today is visible; on a
  different date it starts at 8:00 on the day in view (or the first visible day if the work-week
  anchor falls on a weekend). Select a day heading with the keyboard or pointer to start a meeting
  at 8:00 a.m. that day. Click an empty slot to set a specific time directly.
  The side list shows the next two weeks with a Join button when a meeting is
  near or live. New meeting takes a title, attendees (or a channel), start, end, repeat (none,
  daily, weekly, monthly on a date or on a weekday ordinal, or yearly) and details; the organizer can edit or cancel, anyone can Export .ics. A meeting
  with attendees gets a group chat with a meeting card; a channel meeting posts the card in the
  channel and is in everyone's calendar. Join opens the existing pre-join screen for a call keyed
  to the meeting (it can be joined early). When an earlier meeting expires, keyboard focus stays
  on the surviving agenda row or Join button. On phones the agenda list, the details dialog, the week
  view and the forms are separate full-screen views.
- **Times and zones.** Meetings store UTC instants plus the organizer's IANA zone. A repeat keeps
  the organizer's wall-clock time across daylight saving changes (`ooxml-core/teams` `calendar`,
  `time-zone`; generated occurrences in a DST gap move forward and repeated hours take the first).
  Everything is rendered in the viewer's zone. In the meeting form, a manually entered start or
  end in a [skipped local hour](https://www.nist.gov/pml/time-and-frequency-division/popular-links/daylight-saving-time-dst)
  calls for a correction rather than silently scheduling a different time. A repeat ends never,
  on a date (the end of that day on the organizer's device)
  or after N occurrences. The organizer can cancel or change one occurrence (Edit or Cancel on a
  repeating meeting asks "This event" or "All events in the series"); exceptions are keyed by the
  occurrence's original start and are voided when the series start or repeat changes. If two events
  in a series share a scheduled start after an edit, either can be opened, modified or cancelled
  independently, and both have their own reminders. A meeting can
  last at most 24 hours. The `.ics` carries the organizer's TZID on DTSTART and DTEND with a
  VTIMEZONE derived from `Intl` (yearly rules where the zone repeats them, each change written out
  for ten years otherwise), COUNT or UNTIL (UTC), EXDATE for cancelled occurrences and an
  overriding event with RECURRENCE-ID for changed ones; a UTC organizer gets plain UTC times.
  Attendee addresses do not exist, so names go in the description.
- **Reminders.** Five minutes before an occurrence starts the client announces it through the
  Activity notification path: a toast (View opens the meeting), a desktop notification when the tab
  is hidden, and the chime. Off and Do not disturb silence it, and a reminder held back by Do not
  disturb still fires if the status changes before the meeting starts. Each occurrence is announced
  once per device. The tab must be open: there is no push, email or background reminder.
- **Not implemented.** Meeting lobby, roles, recording, captions, backgrounds,
  free/busy and scheduling assistant, RSVP and invitations outside the workspace, an
  .ics import, external calendar sync, per-chat notification settings and chat search filters.

## Microsoft reference workflows

- [Keyboard and screen reader navigation in the Activity feed](https://support.microsoft.com/en-us/accessibility/teams/use-a-screen-reader-to-check-recent-activity-in-microsoft-teams)
- [File and app tabs in channels and chats](https://support.microsoft.com/en-us/teams/teams-channels/use-a-tab-in-a-channel-or-chat-in-microsoft-teams)
- [File collaboration and channel storage](https://support.microsoft.com/en-us/teams/files/collaborate-on-files-in-microsoft-teams)
- [Web app tabs and their embedding model](https://learn.microsoft.com/microsoftteams/platform/tabs/what-are-tabs)
- [Website tab behavior differs from Teams web apps](https://devblogs.microsoft.com/microsoft365dev/upcoming-updates-to-loading-websites-in-teams-tabs/)

These sources define the first content-workspace scope. They are not evidence
that the remaining features have been matched or exhaustively reviewed.
