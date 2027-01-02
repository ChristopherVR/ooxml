# Collaboration

Several people can edit one workbook at the same time. The editor maps the workbook to a Yjs document through `ooxml-core/xlsx/collab` and joins a room through the shared `ooxml-core/collab` session (the same session and providers the Word and Visio editors use). Every edit is sent as it is made, concurrent edits to different cells merge, and each person sees where the others are.

## Start sharing

From the editor: the Share button at the right end of the ribbon tab row (or **File > Share > Share with people**) opens the Share dialog every Office editor uses: start a session (session name, your name and an optional server) or join one from an invitation link or session name, then copy the invitation link, see who is in the session and stop sharing. Another window or tab that has a workbook open and starts or joins the same session joins it. Without a server, nothing leaves the browser: the session runs over a `BroadcastChannel`. The Share button is announced as the `share` `file-command` first, so a host with its own sharing can cancel it.

From code, set the `collaboration` property (or prop, in every binding):

```ts
editor.newWorkbook(); // a window joining an existing room still needs a workbook open
editor.collaboration = {
	roomId: 'budget-2026',
	serverUrl: 'wss://collab.example.com/rooms', // y-websocket compatible; omit for same-browser only
	user: { name: 'Ada', color: '#2563eb' },
};
editor.addEventListener('collaboration-change', (event) => console.log(event.detail));
```

| Option      | Notes                                                                                                                                                        |
| ----------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `roomId`    | 1 to 128 letters, digits, hyphens or underscores.                                                                                                            |
| `serverUrl` | Base URL of a y-websocket compatible server; the room id is appended.                                                                                        |
| `authToken` | Sent as the `token` query parameter to `serverUrl`, and as the room password over WebRTC.                                                                    |
| `provider`  | A provider factory of your own (any transport, or an existing Yjs provider wrapped with `adaptYjsProvider` from `ooxml-core/collab`). Wins over `serverUrl`. |
| `webrtc`    | Peer-to-peer sync over the host's `y-webrtc`, built with `webrtcProvider` from `ooxml-core/collab`.                                                          |
| `session`   | An existing `CollabSession` created with `sanitizePayload: sanitizeXlsxPresence`. The editor never destroys a session it was given.                          |
| `user`      | `name` (defaults to `authorName`), `color` (defaults to a palette colour), `role` (`viewer` makes the editor read-only).                                     |

While `collaboration` is set, a workbook opened later joins the same room; when the room already has a workbook, the room's content replaces the opened one. Setting it to `null` leaves the room. The imperative forms are `startCollaboration(options)` (resolves once joined), `stopCollaboration()`, `reconnectCollaboration()`, `collaborationState` and `share()` (opens the Share dialog). Every binding forwards `collaboration`, reports `collaboration-change` (`onCollaborationChange`, Vue `collaboration-change`, Angular `collaborationChange`, Svelte `oncollaborationchange`) and exposes `share()` on its handle; unmounting the editor leaves the room.

## What is shared

- Cell values, formulas (with their cached values), number formats and cell formatting.
- Sheets: add, rename, move, delete, hide and tab colour.
- Row heights, column widths, hidden rows and columns, merged cells and defined names.
- Filters and their criteria, the saved sort, frozen panes, split sizes and the view options (gridlines, headings, zero values, right-to-left, formulas), page setup, print options and sheet protection, each setting on its own; document properties and workbook structure protection.
- Notes and replies, hyperlinks, conditional formats, data validation, tables, charts, ink, PivotTables and pictures (floating and in cells), each item on its own.
- Embedded Office files and 3D models with their preview pictures, up to 16 MB each. The camera, lights and rotation of a 3D model that came from a file stay in that file.
- Waterfall, histogram, box and whisker, treemap, sunburst, funnel and map charts. The chart style and the map outlines of a file stay in that file.
- Pictures linked to a web address. Only the address travels: each window shows the picture or the note that it was not downloaded, as its own host decides.
- Shapes, text boxes, WordArt, lines and connectors, and groups of these with the pictures and charts in them; and the order in which all drawings lie on each other. The place of a shape and what it is merge separately, so one person can move a text box while another types in it.
- Form controls: a check box, option button, list, spinner or scroll bar that one person presses changes for everyone, together with its linked cell. Whether a control moves and sizes with the cells is the same for everyone.
- SmartArt with its texts, layout, colours and style.
- The theme (colours, fonts and effects), named cell styles, manual or automatic calculation and iteration, where outlines have their summary, the background picture of a sheet, the pictures in headers and footers, and custom views.
- Each person's selection, drawn in the others' grids as an outline in their colour with their name, and the people in the session as avatars in the title bar.

Undo (Ctrl+Z, the ribbon and the Quick Access Toolbar) undoes only your own edits while the workbook is shared; a collaborator's work is never reverted. When the connection drops, the editor says so and keeps your edits; they are sent when it returns, and a second notice confirms the reconnection.

If you delete a sheet while someone else renames it, Undo brings the sheet back
under the name you saw when you deleted it. If someone has reused that name, the
editor adds a number to distinguish the tabs. In current editors, a direct cell
reference or a defined name that points at the missing sheet shows `#REF!`.
Undo restores the reference. A formula you wrote for a replacement tab keeps
pointing to that tab, whichever one receives the number.

This works for references to individual sheets in the same workbook. References
written by older versions can lack the information needed to distinguish two
tabs. References across several tabs such as `Jan:Mar!A1` and references to a
different workbook keep their existing behaviour.

If two people each delete a different one of the last two visible sheets at the same time,
everyone keeps the same remaining sheet. If the editor with that sheet is offline, editing,
undo, redo and saving pause until that editor reconnects. Joining with a blank
workbook cannot replace the shared sheets during that pause.

Embedded XLSX, DOCX, PPTX and VSDX files travel in full, even those shown as icons.
When one person moves an object while another edits its contents, everyone sees both changes.
Whoever joins later can save the file with the workbook too. A file can be up to 16 MB with
a PNG, JPEG or GIF preview up to 4 MB. Each editor reads up to 512 files totalling 32 MB
per sheet. Earlier versions can remain in the room after a change or deletion.

While a replacement file is arriving, you can move or delete its object. Wait for
the new file before editing its contents. If two people fill the last slot at once,
one person may see an extra object until there is space for everyone to receive it.

## What is not shared

When two people change the same item or setting at once, the last change wins, the same in every window. Zoom, Normal and Page Layout view, the scroll position and the selection are each person's own. ActiveX controls, unsupported embedded objects, 3D models over 16 MB, SmartArt with a layout that is not one of Office's own, pictures over 4 MB or in a format other than PNG, JPEG or GIF, pictures linked to a file on disk, and waterfall, treemap and similar charts with a picture fill or the data of another workbook stay in each window and are saved from there (inserting such a picture, chart or object while sharing says that it is only on this device). The macro of a shape or button, the hyperlink of a shape, what a connector is attached to, and the formatting of single texts in SmartArt are never sent: they stay in the file that has them. Charts and pictures cannot be grouped or ungrouped while somebody in the workbook uses an older version. Row and column inserts and deletes travel as the cells they move, so a concurrent edit to a moved cell lands at its old address. A formula a collaborator typed with a sheet name that was renamed at the same time keeps the old name. The conflict rules are listed in the `ooxml` repository (`docs/shared/collab.md`).

## What the host owns

The editor ships no server. Your application owns the transport (the server URL or provider), authentication and authorization (roles are advisory in the client), room persistence, and when and from which window the workbook is saved: the editor does not coordinate simultaneous saves. This is not Excel co-authoring and does not claim parity with it.
