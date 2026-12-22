# Limitations

OpenTeams is in beta. This page lists what it does not do, so you can decide
before you rely on it.

## Not Microsoft Teams

OpenTeams is not Microsoft Teams, is not affiliated with Microsoft and makes no claim of feature
parity. It implements:

- channels, posts with replies and thread panes, reactions, author-only edit and delete, search and unread counts;
- 1:1 and group chats, each in its own room that only its members can join;
- an Activity feed and in-page notifications (a toast, a browser notification while the tab is open, a sound);
- a calendar with meetings, repeats, reminders and `.ics` export;
- presence: who is online, typing, a status you set (available, busy, do not disturb, be right back, away, offline) with an optional reset time, a status message and automatic away when idle;
- pinned messages shown in a bar at the top of the channel (any member can pin or unpin);
- meetings in a channel: audio, video, screen share and raise hand, with a pre-join screen;
- files shared in the conversation as links, with Word, Excel, PowerPoint and Visio files
  recognised by name.

Press Ctrl+Alt+E while focused in the workspace to jump to message search. Use Up and Down to
move between results, then press Enter to open the conversation and focus the matching post or reply.
Press Escape in the search box or on a result to clear search and return focus to the box.
When no messages match, the search status announces that without moving focus.
Search matches message text, sender names or shared filenames. It does not read file contents.
Press Alt+Shift+R to focus the visible conversation or thread composer, following the
[Microsoft Teams web shortcut](https://support.microsoft.com/en-us/accessibility/teams/keyboard-shortcuts-for-microsoft-teams).
The shortcut does not move focus out of a text field or dialog and leaves the draft unchanged.
If someone leaves while @mention suggestions are open, any remaining options keep a valid
keyboard selection without moving focus out of the draft.
Confirming a character with an input method editor does not publish a profile status message.
Escape during composition does not dismiss the profile status editor or workspace Settings.
In Settings search, Escape clears a nonempty query without moving focus; a second Escape closes Settings.
With focus in the Emoji picker, Escape closes it and returns focus to Emoji without closing the thread or changing the draft.
Reopening New chat starts with an empty search and no selected people.
Calendar agenda Join buttons include the meeting time to distinguish meetings with the same title.
The Calls list identifies the channel in each Meet now and Join button’s accessible name.
Editing or cancelling a recurring meeting focuses the occurrence choice; Back returns to the action that opened it.
When F6 or Shift+F6 enters a message pane, focus lands on its latest message. Up and Down
then move between messages without leaving that conversation or thread. A focus ring follows the
focused message or system notice, including in high contrast. Arrow keys on message buttons
keep their normal behavior.
Quick reaction buttons indicate whether you have added that reaction, independently of other people.
In a channel's tab strip, Left and Right move focus, Home and End jump to the ends,
and Enter or Space opens the focused tab.
Removing the active shared tab returns keyboard focus to Posts.
In Add a tab, Back returns keyboard focus to the app you chose.
Archiving the active channel focuses the heading of the channel selected in its place.
In the expanded pinned messages list, Escape closes the list and returns focus to the pinned count.
Unpinning by keyboard returns focus to the count when other pins remain, without closing the list.
Activity read and unread buttons describe the notification they act on.
Unpin buttons identify the author and message preview, or the filename for a file-only post.
In Activity, Ctrl+Alt+U shows unread items, Ctrl+Alt+M shows @mentions, and Ctrl+Alt+K marks all
items as read. These shortcuts do not run when typing in a field or interacting with a dialog.
The calendar marks today as the current date for assistive technology when it is in view.
In Followed threads, a post without text is identified by its first attachment's filename.
The read and unfollow buttons give assistive technology the channel and post preview as context.
When unfollowing or marking a thread as read removes a row, focus moves to a remaining thread
or returns to the Followed threads heading if the list is empty.
Drafts with no message text show the first attachment's filename. Filenames survive a reload, but
files must be reattached or discarded before sending. The discard button gives assistive technology
its conversation and preview as context. After discarding a draft, focus moves to the next draft
(or the previous one if you discarded the last row). When no drafts remain, focus moves to the
Drafts heading.

It does **not** implement recording, background blur, live captions, push or email notifications
(notifications work only while the app is open), invitations outside the workspace or RSVP.

## Content workspace

Word previews read-only; Excel offers local editing and saving new channel copies
when storage is configured; Visio uses its existing viewer.
There is no coediting, overwrite or versioned save-back. PowerPoint opens in a
native preview; a host can supply an embedded viewer page instead. Missing integrations are reported in the pane.
Opening a file in the main workspace preview focuses its filename. Loading the contents does not move focus again.
Closing a preview opened from Shared or Files restores focus to its file row, or to Search if the row is gone.
In a presentation preview, reaching the first or last slide keeps focus on the navigation control.
Text reads are limited to 2 MiB and native Office reads to 32 MiB. The interface is available in
English, German, Spanish, French, Simplified Chinese, Japanese and Korean (the `locale` prop); text people wrote is
never translated.

Files views support direct upload, blank Excel creation and metadata search when
storage is configured. In Shared, the current sort column exposes its direction to assistive
technology. Uploads show a busy state and allow cancellation and retry, with no byte progress.
In Shared, a search with no matching files announces that without moving focus.
Retrying from the same Shared pane reuses files whose upload already completed.
An abandoned batch or an upload that ends without confirmation can leave files that are not
referenced by any message; the reference server removes its partial uploads and lets the uploader or a
moderator delete the rest (`DELETE /files/<scope>/<name>`), but does not remove them on its own.
The reference server limits private chat files to the chat's members and counts storage per
workspace; channel files are readable by every signed-in user of the server. Folders, document
content indexing and file version history are not implemented.

Markdown supports headings, bullets, flat numbered lists, quotes, fenced code, basic emphasis and web
links, flat task lists, top-level pipe tables and file-relative web links. It does not
implement full CommonMark/GFM, nested structures or reference links. Raw HTML is displayed as text.

Websites and HTML attachments use a sandbox without same-origin, popup or top
navigation permission. Some sites block embedding or require permissions this
sandbox does not grant. External open remains available. File and website tab
definitions can be shared in channels; the embedded app platform, authentication
and permissions of Microsoft Teams are not implemented. Tab creator checks run
in the client and require server authorization to become enforceable.

## Security and privacy

- **No end-to-end encryption.** Chat travels as Yjs updates through your server, which can read
  and stores them. Uploaded files are stored as they are. Call media is DTLS-SRTP between peers (a
  TURN relay cannot decrypt it).
- **Authorization is the server's job.** With accounts, the reference server checks authorship
  and moderator roles on every update (see [authorship and moderators](https://github.com/ChristopherVR/ooxml/blob/main/viewers/teams/server/README.md#authorship-and-moderators));
  without accounts the user is a claim, the checks run only in the client, and a hostile client can
  write anything the server accepts.
- **Authentication is required by default.** The reference server refuses to start unless it has
  accounts, an `authenticate` hook or `authorizeSync`; `--insecure-dev` opts into an open development
  mode with a warning. With accounts it signs sessions for configured users (or your `authenticate`
  hook) and takes the user id from the session, and `authorizeSync` can decide access per room (a
  server with only `authorizeSync` offers sync alone: no sign-in, files or calls). A
  shared `TEAMS_TOKEN` alone is one secret stored in the browser, not per-user authentication, and
  user ids are claims. There is no SSO, password reset or team and channel access control. See [what the reference server does not do](/server#what-the-reference-server-does-not-do).
- **Presence is advisory and unauthenticated**, like any Yjs awareness: a client can claim any
  name.
- Everything a peer sends is re-validated when read back and rendered as text, never as markup.

## Scale

- **Mesh calls** connect every participant to every other one. That needs no media server and
  works for a handful of people (the default cap is 12), not a webinar.
- **History grows.** The reference server keeps one snapshot per room and compacts it when the room loads and every 6 hours by default (`TEAMS_COMPACT_INTERVAL_MIN`).
- **One server process.** The reference server keeps rooms in memory and does not scale
  horizontally.

## Local mode and the live demos

`mode: 'local'` uses `BroadcastChannel`, so only tabs of the same browser on the same site see
each other. Nothing is sent to any server, files are shared by name only (there is nowhere to upload
them), and the shared document is kept in that browser's `localStorage`. The
[live demos](/demos) run this way because GitHub Pages cannot host a server.

## Calls across networks

Public STUN works on open networks. Behind symmetric NAT or strict firewalls you need your own TURN
server; without it, some calls will not connect. Cameras and microphones need `localhost` or
HTTPS.
