# Privacy and network use

This file lists every way the code in this repository can send data off the reader's device,
and everything it keeps on the device. It covers the published packages (`ooxml-core`,
`ooxml-ui` and every package under `viewers/`), the OOXML Office suite (`viewers/office-suite`,
`site/`), the desktop shell (`desktop/`), the MCP servers (`mcp/`) and the documentation sites.

The libraries are local-first. Opening, rendering, editing and saving a document happens in the
browser (or in Node) and never uploads the file. Nothing here collects analytics or telemetry,
reports errors to a service, or checks for updates against a server of ours. There is no server
of ours: every endpoint below is either a fixed third party named here, or one that the host
application or the user configures.

When a statement here and the code disagree, the code is wrong or this file is out of date:
please [open an issue](https://github.com/ChristopherVR/ooxml/issues). A change that adds a
network request must update this file in the same commit.

## Summary

| What                                               | Goes to                                                                                                                                                            | On by default                                                                         | Turn it off or redirect it                                                                                                             |
| -------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------ | ------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| PowerPoint: fonts not installed or embedded        | `fonts.googleapis.com`, `fonts.gstatic.com`                                                                                                                        | Yes                                                                                   | `googleFonts` option; File > Options > Trust Center; suite setting                                                                     |
| Word, Excel, Visio: fonts not installed            | `fonts.googleapis.com`, `fonts.gstatic.com`                                                                                                                        | No (yes in the suite)                                                                 | `googleFonts` property; Trust Center (off by default); suite                                                                           |
| PowerPoint: linked pictures, media, sounds, embeds | Any URL the deck links to                                                                                                                                          | No: only after Enable Content                                                         | `allowExternalContent` option; Trust Center; suite setting                                                                             |
| PowerPoint: Share / Broadcast without a server     | `wss://y-webrtc-eu.fly.dev`, public STUN                                                                                                                           | Only when the user starts it                                                          | Configure a signaling server or `serverUrl`                                                                                            |
| PowerPoint: Share / Broadcast with a server        | The host's or user's server                                                                                                                                        | Only when the user starts it                                                          | Do not start a session                                                                                                                 |
| PowerPoint (Node): signature inspection            | The OCSP responder named in the certificate                                                                                                                        | When a signature value verifies                                                       | `checkRevocation: false` (see below)                                                                                                   |
| PowerPoint: live captions in a slide show          | The browser's speech recognition service, chosen by the browser's maker                                                                                            | No: only after the presenter turns captions on, and allows the microphone             | Leave captions off; refuse the microphone; `customization: { captions: { enabled: false } }`                                           |
| PowerPoint: Rehearse with Coach                    | Nowhere; the host's `coach.speech` service, or the browser's maker with `allowsOnlineSpeech`, or for a language to download                                        | No: the person starts it, and ticks each service that gets the voice                  | `customization: { coach: { enabled: false } }`; details below                                                                          |
| PowerPoint: Design Ideas with a host's service     | The service the host puts in `customization.designer.provider`. Without one, nowhere                                                                               | No (host must provide it)                                                             | Leave `provider` out; `customization.designer.enabled: false`                                                                          |
| PowerPoint: AI assistant                           | The connection the host configures                                                                                                                                 | No (host must enable it)                                                              | Do not pass `ai`                                                                                                                       |
| Teams: sync and signaling                          | The configured `syncUrl` and `signalingUrl`                                                                                                                        | Only when a server is configured                                                      | Local mode                                                                                                                             |
| Teams: calls                                       | `stun:stun.l.google.com:19302`, then peers                                                                                                                         | Yes, when a call starts                                                               | `iceServers` (your own STUN/TURN, or `[]`)                                                                                             |
| Teams: website tabs                                | The URL a member added                                                                                                                                             | When the tab is opened                                                                | Do not add or open website tabs                                                                                                        |
| Suite: AI assistant                                | The provider the user or policy selects                                                                                                                            | No (offline by default)                                                               | `ai-config.json`                                                                                                                       |
| Suite: shared AI chat credentials                  | The policy's `collaboration.credentialsUrl`                                                                                                                        | No (host must configure it)                                                           | Leave `collaboration.credentialsUrl` empty                                                                                             |
| Suite: OneDrive                                    | `graph.microsoft.com`, Microsoft sign-in                                                                                                                           | No (host must enable it)                                                              | Do not configure it                                                                                                                    |
| OneDrive: live changes of an open file             | `graph.microsoft.com`, and a WebSocket to the Microsoft host that Graph names for the drive                                                                        | No (host must set `live`)                                                             | Leave `live` out; `live: { notifications: false }` for no WebSocket; the AutoSave switch                                               |
| Suite: app updates                                 | The suite's own origin (`sw.js`)                                                                                                                                   | Yes                                                                                   | Not applicable (same origin)                                                                                                           |
| Any product: hyperlinks, help links                | The link target, in a new tab                                                                                                                                      | Only when clicked                                                                     | Not applicable                                                                                                                         |
| Office Add-ins: Microsoft handoff                  | `marketplace.microsoft.com` or the host's configured HTTPS destination                                                                                             | No. Requires host opt-in and a click on the Marketplace link.                         | Set the storefront to `'off'`                                                                                                          |
| Excel, PowerPoint: Forms                           | `forms.office.com`, `forms.cloud.microsoft`                                                                                                                        | Only when the user opens or loads a form                                              | Leave the form unopened or close the response dialog                                                                                   |
| Word: linked pictures                              | The web addresses of the pictures a document links to                                                                                                              | No                                                                                    | Leave `customization.allowExternalContent` unset                                                                                       |
| Excel: linked pictures                             | The web addresses of the pictures a workbook links to                                                                                                              | No                                                                                    | Leave `customization.allowExternalContent` unset                                                                                       |
| Excel: Edit Links, Refresh and Refresh All         | Nothing by the editor. The host's `customization.dataSources.linkedWorkbooks` and `.connections` providers decide where linked files and connection data come from | No (host must provide them; without them the commands are off with a reason)          | Leave `dataSources` unset                                                                                                              |
| Excel (core engine only): `WEBSERVICE`             | Any `http:`/`https:` URL in the formula                                                                                                                            | No: the Excel editor never evaluates it; a core host must pass `providers.webservice` | Omit `providers.webservice` or restrict `allowedOrigins`                                                                               |
| Excel: `IMAGE` formula image fetcher               | The formula's `https:` source URL                                                                                                                                  | No (host supplies the fetcher)                                                        | Omit `imageProvider` on the editor or binding, `providers.image` in core, or the fetcher. Restrict destinations with `allowedOrigins`. |
| Word, Excel, Visio: Share                          | The server the user or host names; else other tabs of this browser only                                                                                            | Only when the user or host starts a session                                           | Do not share, Stop sharing, or set `collaboration` to `null`                                                                           |
| Word: Online Video search                          | The host's `onlineVideoSearch` provider (YouTube's API with the optional adapter); result thumbnails from the addresses it returns                                 | No (host must provide one)                                                            | Leave `onlineVideoSearch` unset                                                                                                        |
| Word, Excel: @mention people search                | The host's `customization.people` provider: the text typed after the `@`                                                                                           | No (host must provide one)                                                            | Leave `customization.people` unset                                                                                                     |
| Word: spelling and grammar while typing            | The host's `customization.proofing` services: the words and paragraphs of the document                                                                             | No (host must provide one and set `asYouType`)                                        | Leave `asYouType` unset, or turn off "Check spelling as you type" (Options > Proofing)                                                 |
| PowerPoint: spelling and grammar while typing      | The host's `customization.proofing` services: the words and paragraphs of the text box being edited                                                                | No (host must provide one and set `asYouType`)                                        | Leave `asYouType` unset, or turn off "Check spelling as you type" (Options > Proofing)                                                 |
| Word: INCLUDETEXT and INCLUDEPICTURE fields        | Nothing by the editor. Update Field, the Field dialog and "Update fields before printing" give the file name to the host's `fieldFileSource`, which decides        | No (host must provide it, and is then asked for each file)                            | Leave `fieldFileSource` unset                                                                                                          |
| Host-supplied document URLs                        | The URL the host passes                                                                                                                                            | Only when the host passes one                                                         | Pass bytes instead                                                                                                                     |
| Host font files (`fonts`, every product)           | Only the `src` URL of a `{ family, src }` entry the host names                                                                                                     | Only when the host passes a URL entry                                                 | Pass bytes or a `FontFace` instead                                                                                                     |

Every request also sends what any browser request sends: the reader's IP address, the browser's
user agent and, for some requests, a `Referer`. That is the main privacy cost of each third-party
destination above, even when no document content is sent.

## Proofing providers and Excel's host links

Review > Spelling, Thesaurus and Translate in Word, Excel and PowerPoint, and Thesaurus in Visio,
make no request by default. They work through providers a host passes in `customization.proofing`
(`SpellingProvider`, `ThesaurusProvider`, `TranslationProvider`); without one Thesaurus and
Translate are disabled, and Spelling is the browser's checker in Word and PowerPoint and disabled
in Excel. Only after the user starts a command does the editor give the provider the words of the
document, sheet or presentation (Spelling), the looked-up word (Thesaurus) or the selected text or
cell text (Translate); the provider the host chose decides where they go. Words added to or taken
from Custom Dictionary go to the same spelling provider, which keeps the list: the editors store
none. Leaving `proofing` unset turns all of this off.

**While you type.** A host can set `proofing.asYouType: true` to have the text checked without a
command, as Office does. This is off by default, also for hosts that already pass a provider: they
gave it for commands only. With it, Word sends the text of the open document to the host's
`spelling` provider (its words) and `grammar` provider (its paragraphs), the paragraphs on screen
first and the rest after them, in small batches after each pause in typing (or every five seconds
while the text keeps changing), with the language of the text. The open header, footer or note is
part of it. In a shared document that includes what the other people wrote, and the editor of each
person who has the check on asks for itself. Left out are text marked "Do not check spelling or
grammar", tracked deletions, hidden text, comments, field codes and whatever the document hides
(Hide spelling errors, Hide grammar errors). Text an input method is still composing waits until it
is done. Nothing is sent while the editor is read-only, while the document is marked as final or
protected (other than for tracked changes), or once the reader turns off File > Options > Proofing >
"Check spelling as you type", which says where the text goes. Answers and the words passed over with
Ignore All stay in memory until the document closes. The browser's own checker is off meanwhile,
unless the host supplies only `grammar`. If the provider fails, it is asked again after 5 seconds,
then less and less often, and the document stays unmarked.

PowerPoint sends less: only the text of the shape or text box being edited, while it is edited, with
its language and without fields and runs marked "Do not check spelling or grammar". Slides, notes
and tables that are only shown are not sent. For a host that sets `asYouType`, File > Options >
Proofing > "Check spelling as you type" starts on, unless the host set another default or the reader
had already chosen; turned off, nothing is sent and nothing is marked. A presentation that cannot be
edited has no open text box, so nothing of it is sent. Browsers that cannot draw the marks (Firefox
before version 146, and others without CSS custom highlights) keep their own checker and send
nothing to the host.

In Excel, the Help tab buttons (`customization.help`) and File > Account (`customization.account`) open a
host-given `https:` or `mailto:` link, or run a host callback, only when the user clicks; the
profile picture is an `https:` URL the host chose and is loaded with no referrer. Without those
options the buttons are hidden and nothing is requested. Nothing new is kept on the device.

## Excel in-cell images and linked data

Recalculating an `IMAGE` formula can hand its HTTPS source URL, including its path and query, to
an explicitly provided host fetcher. The built-in cache requests no credentials, referrer or
redirects. It bounds response bytes and raster dimensions before display. Missing fetchers give
`#BLOCKED!` and network failures give `#CONNECT!`. The image cache lives in memory. Cached linked
data cards and package-local pictures require no network access. `LinkedDataTypeProvider` is a
reserved host interface. No refresh operation calls it or contacts a data service.

## Word linked pictures

A document can link a picture at a web address instead of embedding it.

- **Trigger:** showing such a picture in the text, a header, a footer or a note, only when the host
  sets `customization.allowExternalContent: true` on the Word editor.
- **Sent:** a request to the linked `http:` or `https:` address, without a referrer, which tells that
  server that the document was opened. Cookies follow the browser's own rules for images.
- **Default:** off. The frame then says that the picture was not downloaded. There is no bar and no
  user setting that turns it on. The PDF export and the server-side packages never request one.
- **Any address:** with the option on, a document or a co-author chooses the address, so it can also
  make the browser send requests to `localhost` and to servers on the reader's own network. Set the
  option only for documents and co-authors you trust. Addresses with a user name or password are
  never requested directly; where a server redirects a request cannot be checked.
- **Shared rooms:** the address travels with the document; each participant's host decides.

## Text copied in Word

Nothing is sent over the network by Copy, Paste or dragging. Copy writes the selected text to the
clipboard of the operating system, as plain text and as HTML, which other programs on the device,
and pages that you let read it, can read.

- The HTML says more than the text shows, so that a paste in the editor is complete: the formatting
  and style names of the selected paragraphs and tables, field instructions, the author and date of
  tracked changes, the names of bookmarks, the numbers of notes and comments, the names that pictures
  have inside the file (such as `word/media/image1.png`), and the settings (such as title and tag) of
  content controls that are selected as a whole.
- Text that is deleted as a tracked change, and hidden text, is copied with the text around it, also
  while Show Markup leaves it out of the view.
- It does not hold the text of footnotes, endnotes and comments, style and list definitions, or
  shapes and charts. It holds a random name for the copy instead. Those parts, and the document as it
  was, stay in the memory of the page for its last eight copies and drags, also after that document
  is closed, and are gone when the page is closed or loaded again.
- Copy and Cut (not dragging) also write a format of their own,
  `application/x-ooxml-docx-copy+json`, so that the editor in another tab or window, or in this page
  once it is loaded again, can paste the text complete. **Default:** on. The host turns off both
  writing and reading it with `customization.copyBetweenWindows: false`. It holds only what the
  selected text uses: the text of its footnotes and endnotes, the comments on it when all the text
  they are on is selected (with their replies, authors and dates), its bookmarks, the definitions of
  its styles and lists, and its shapes, text boxes, charts (with the values they show, not their
  workbook) and pictures. SmartArt, and a shape or group that the editor keeps as the file has it
  (with a shadow, a picture or a chart, for example), comes as a small file with its parts; a chart in
  it brings its whole workbook, so also cells that the chart does not show, without its author and
  properties. Such a drawing is prepared, in memory only, when it has been selected for a moment.
- When the browser uses the asynchronous clipboard API it can label this format
  `web application/x-ooxml-docx-copy+json`. The ribbon and context menu ask for it during
  **Paste** only when the same clipboard item contains HTML marked as a copy the page does
  not already have. **Keep Text Only** skips it. The browser can refuse access.
- The rest of the document, its name and its properties are not in it. Pictures lose the text, camera
  and location data stored in their file; one of a kind other than PNG, JPEG or SVG, a picture linked
  to a file or web address, and a drawing that names a folder or file on the device are left out.
  Browsers keep the format from other kinds of programs only by its name: a program that looks for it
  can read it.
- What another page puts on the clipboard cannot stand for a note, comment or tracked change of the
  open document. That format is checked when it is pasted, and nothing it names is downloaded.

## Copying embedded files in Excel

Copying or cutting embedded Office files puts a generic label and an HTML marker on the system
clipboard. The marker changes on each copy. The clipboard contains no file bytes or cell values.
The page keeps the files, their names and their previews in memory (one copy at a time, up to
64 MB), so that any workbook open in the same page can paste them, also after the first workbook is
closed. They are gone when something else is copied in an Excel editor of the page, when the last
Excel editor is removed from it, or when the page is closed or loaded again. In a shared workbook
the usual sharing rules apply to what is pasted. A host can disable copying with
`capabilities.copy: false`.

## Excel linked pictures

A workbook can link a picture at a web address instead of embedding it.

- **Trigger:** showing a sheet with such a picture, only when the host sets
  `customization.allowExternalContent: true` on the Excel editor. The picture can be one of the
  file or one that a co-author's file brought into a shared workbook.
- **Sent:** a request to the linked `http:` or `https:` address, without a referrer, which tells that
  server that the workbook was opened. Cookies follow the browser's own rules for images.
- **Default:** off. The frame then says that the picture was not downloaded. There is no bar and no
  user setting that turns it on. PDF export never requests one.
- **Any address:** with the option on, a workbook or a co-author chooses the address, so it can also
  make the browser send requests to `localhost` and to servers on the reader's own network. Set the
  option only for workbooks and co-authors you trust. Addresses with a user name or password are
  never requested directly; where a server redirects a request cannot be checked.
- **Shared rooms:** the address travels with the workbook, which by itself requests nothing. Each
  participant's host decides, so with the option on, opening the sheet tells the linked server
  about every participant.

## Excel data connections and external links

Edit Links, Queries & Connections, Refresh and Get Data make no request of their own. Update Values
and Refresh call the host's optional `customization.dataSources` providers: `linkedWorkbooks.resolve`
receives the link target stored in the workbook (a path or address) and what the file is for
(`purpose`, see below) and returns file bytes, and
`connections.refresh` receives the connection's name, kind, source and query name (never a
connection password) and returns a table. `getData.load` receives only which Get Data entry the user
chose (web, database or other) and returns a table for a new sheet. What a provider fetches, and where from, is the host's
business; returned data is bounded (rows, columns, cells, text length) and only ever becomes cell
values. When the host returns a `connection` with that table, its name, description and source are
saved in the workbook, and Refresh passes them to `connections.refresh`. A file the user picks with Change Source > Browse or Get Data is read in the browser and not
sent anywhere. Power Query (M) scripts are carried in the file and never run. Nothing new is kept on
the device.

`purpose` is `values` when Edit Links reads the cells of the linked file, and `macro` for a button,
picture, shape or chart whose macro is in another workbook. The spreadsheet editor asks for `macro`
only after the user has clicked the object and confirmed a dialog that names the macro, the file and
the stored link target: opening, showing or scrolling a workbook never resolves a link. Without a
provider the user picks the file, which is read in the browser and not sent anywhere. The file is kept
in memory only while the workbook is open.
`customization.activeContent.linkedMacros: false` turns that off, and `disable-macros` does too.

## Screenshots and screen recordings

- **Trigger:** selecting Screenshot or Screen Clipping in PowerPoint, Word or Excel, or
  starting a Screen Recording in PowerPoint. The browser asks the user which surface to share
  each time. For a recording, the user can also share supported surface audio, request pointer
  inclusion or exclusion, and crop to an area of the already-shared surface in memory.
- **Data:** the selected screen, window or tab is processed in memory. A screenshot or recording
  is embedded in the open document only when inserted. The capture stops when the user finishes
  or cancels and its permission is never stored by the app.
- **Network:** capture makes no network requests. If the user inserts the result into a shared
  document, the existing collaboration settings govern transfer to peers. Photo Album and Reuse
  Slides read the chosen files locally. Existing linked-content rules apply to links in reused slides.

## Local 3D models and Office objects

Insert > 3D Models and Insert > Object in PowerPoint, Word and Excel read only the selected local
files. The editor stores the chosen file and a generated image preview in the document when
Insert completes. Local insertion makes no network request.

PowerPoint shares the inserted file and preview through Share or Broadcast when a session is
active, subject to the room's asset limits below. Word's opt-in collaboration also sends the
inserted bytes and preview to the host-configured room transport as document assets. Leave the
room or omit the collaboration configuration to keep insertions local.

## PowerPoint (`ooxml-ui/pptx` and the `pptx-*-viewer` packages)

Opening a multi-slide presentation can load the preview renderer from the origin that serves
the application's JavaScript. The request carries the asset URL and standard browser request
metadata, with no document data or filename. Hosts can bundle the renderer with their app to
avoid a separate request.

### Ink to Math

The recognizer is off by default, and none is built in. A host can opt in once for every
product with `setInkMathRecognizer` (`ooxml-ui`, also exported by `ooxml-ui/pptx`), and
PowerPoint can still be given its own with `configurePptxDraw` and a `recognizeMath` callback,
which takes precedence for that viewer. The callback receives the strokes only: each stroke's X/Y
points in CSS pixels, with no document content, file name, colours or timing. In PowerPoint,
clicking Ink to Math sends the selected strokes' slide-local coordinates. In Word (Draw > Ink to
Math and Equation > Ink Equation) and Excel (Draw > Ink to Math), the Ink Equation dialog sends
the strokes written on its pad, a moment after each stroke; the recognized LaTeX is shown for
checking before anything is inserted. The host chooses where the callback runs and any
destination it uses; the products make no recognition requests themselves. Cancelling, clearing
the pad, writing another stroke, changing slides, or closing the dialog or Draw aborts the
pending request. Remove the recognizer (`setInkMathRecognizer(undefined)`) to disable the
commands again.

Picture Format reads the selected local PNG or JPEG, or an embedded picture's
local object URL, when a picture editing command is invoked. The browser loads
the picture worker from the application and processes the bytes on the device.
The worker receives no remote picture URLs. Keep Changes stores the edited
bitmap, original bitmap and marks in the presentation through the existing
save path. When AutoSave or AutoRecover stores a presentation snapshot, that
snapshot can include the picture edits. The existing AutoSave and AutoRecover
settings control those snapshots.
During an active PowerPoint collaboration session, a picture edit also shares
the edited image, its original bitmap and removal marks with the room through
the existing collaboration transport. Leave the room to keep edits local.

### Live captions in a slide show

Captions use the browser's speech recognition (`SpeechRecognition`, or `webkitSpeechRecognition`).
**In some browsers, Chrome among them, this sends the microphone's sound to a server of the
browser's maker while captions are on.** The viewer sends nothing itself, cannot tell where a
browser does the work and does not ask it to stay on the device. It gives the browser the spoken
language and gets text back; it stores neither the sound nor the text. In a browser without speech
recognition, captions only say that they are not supported.

Captions are off whenever a presentation is opened. The choice is kept neither in the file nor on
the device; only the spoken language is a saved preference. They start when the presenter turns
them on, and the browser asks for the microphone first. While they are on, listening starts again
whenever the browser ends it, as it does after a silence. It does not start again once the
microphone is refused, taken away or missing: the captions then say so until they are turned off
and on. Undo and changes that others store in the file never turn captions on or off.

One setting is behind every command, in every package: Subtitles on the Slide Show tab and in the
Present menu, the subtitles box in Set Up Slide Show, Captions in Presenter View, and `J` during a
show. Turned on before a show, captions listen from its first slide on, and again in later shows
until the setting is cleared. Clearing it, or the end of the show, stops the listening at once: what
the browser heard but had not answered yet is dropped. Presenter View on a phone has no captions and
does not listen.

With Presenter View, the caption text also goes to the audience window with the rest of the show's
state (`BroadcastChannel`, or the `channel` of the host's `presenterSession`). An audience window
never listens.

Hosts turn captions off altogether with `customization: { captions: { enabled: false } }`: every
command above is then hidden, `J` does nothing and speech recognition never starts. Hiding only the
ribbon command (`slideShow.captions.subtitles`) leaves the box in Set Up Slide Show and `J` working.

### Rehearse with Coach

Slide Show > Rehearse with Coach asks for the microphone only after the person chose Start rehearsing
in its first dialog, and lets go of it when the show ends (before the question about ink on the
slides), when the microphone is unplugged, when another presentation is opened, or when the viewer goes
away. **The sound is
measured on the device, a tenth of a second at a time, and is then gone.** The viewer records nothing
and sends nothing. During the rehearsal it keeps numbers (level, pitch, pauses, times) and the words it
counts; the report shows numbers and single words, never what was said in full. The report is
gone when it is closed. The spoken language and the choices of the first dialog are remembered until
the page is closed; nothing is written to the device or into the presentation.

Words are recognised only in one of these ways, and when one fails no other takes its place:

- **On the device**, where the browser offers that (`processLocally` of `SpeechRecognition`). The
  viewer tells the browser never to send the sound, and does not start it in a browser that cannot
  promise that. When the browser first needs the language, the dialog offers a Download button; a
  click on it makes the browser get the language from its maker. Nothing is downloaded without the click.
- **By a service of the host**, with `customization: { coach: { speech } }`. The dialog names it. It
  gets the sound of the microphone and the language while a rehearsal runs, only once the person
  ticked it; that tick is remembered until the page is closed.
- **By the browser's online service**, only when the host sets `allowsOnlineSpeech: true`. The
  dialog then says that the voice goes to the maker of the browser, and the box is empty before every
  rehearsal. The OOXML Office suite, the desktop app and the demos do not set it, and no link to
  the public demos can.

Otherwise the report has only what the sound tells. A break in the rehearsal turns the microphone's
sound off and ends the recognition; so does a tab that is hidden, until it is shown again. Live captions keep their own rule (above): turned on during a rehearsal, they take over
the recognition, and the coach then says that they may send the voice away.

`coach: { enabled: false }` removes the command. `allowsDeviceSpeech: false` leaves out the
recognition on the device and its download. A viewer in an `<iframe>` needs `allow="microphone"`.

### Recording a slide show

Record > From Beginning and From Current Slide (also Record on the Slide Show tab and beside the tabs)
ask for the microphone only after the person chose Start recording in the first dialog. It is on while
that slide show runs, a bar over the show says so, and it is let go when the show ends in any way,
when the microphone is unplugged, when another presentation is opened, or when the viewer goes away.
Where the browser wants a second click before a full screen, the microphone is muted until then. A break turns its sound off; so does
a page that is hidden, until it is shown again. **The sound is recorded and converted on the device and
sent nowhere.** It is held in memory until the person keeps it, which also happens when the last dialog is
closed, or discards it.

A kept recording is embedded in the presentation, one sound for each slide, and from then on goes
wherever the presentation goes: into the saved file, into the copy that AutoSave and recovery keep on the
device, and to the others in a shared session, unless it is too large for that session. The first dialog says
that others in a shared session get it. When live captions are on at the same time, their own rule
(above) holds, and the bar says that they may send the voice away. A viewer in an `<iframe>`
needs `allow="microphone"`.

`disabledFeatures: ['recordNarration']` turns this off: the commands then only rehearse the times of the
slides, without the microphone, as they do where the presentation is only read.

Record > Clear Recording takes the narration off the slides. As with other deleted media, an undo can
bring it back until the presentation is closed.

### Design Ideas

Design > Design Ideas makes its ideas on the device. The pane, its texts and, for a list, the SmartArt
layouts load from the application's own origin when they are first needed. Nothing of the
presentation is sent anywhere and nothing is stored; an idea becomes part of the slide only when it is
picked.

A host can add its own service with `customization: { designer: { provider } }`. While the pane is
open, that service then gets the slide on screen, again after each edit that rests for a second, and
again for a slide shown much earlier: the text of its title and its list or text, alternative texts,
the kinds, ids, positions and sizes of its objects, the slide's size, the theme colours and the
language of the viewer. Pictures, notes, comments, the name of the file, alternative texts that are
the file name of a picture, and who wrote the slide or is in the session are not part of it. The pane
says who gets the text. A slide is not sent when Design Ideas does not work on it (its message in the
pane says why: no title or list, drawn shapes, too many pictures), when it is read-only or when
somebody else has it open in a shared session.

`designer: { enabled: false }` removes the command and the pane.

### Cameo camera preview

The Cameo button on a live slide surface can activate the device camera after the user
chooses it and the browser grants permission. Video is displayed locally and the track
stops when the preview is turned off or removed, and when another slide is shown. The slide file
contains a stock poster and the live-feed descriptor.

While the camera is on, the thumbnails and the slide sorter show a small still of it, taken again
every three seconds. It is kept in the page's memory only, until the camera is turned off or the page
closes: it is not saved, exported or sent to a shared session.

The list of cameras on a Cameo and in Record camera clip comes from the browser, which tells the
names after the user allowed the camera. Choose camera in that dialog turns the camera on for a
moment to ask for this. The names are not kept. The camera a user picks is kept in localStorage
(`cameraId` in `pptx-viewer-prefs`, the browser's own id of the device for this site) and used by
both. Picking Default camera, or clearing the preferences under File > Account > Storage & Privacy,
removes it.

Record > Cameo > Record camera clip requests camera access when the user selects Record.
Microphone access requires selecting Include microphone. Recording happens locally and the
clip becomes embedded video in the presentation if the user selects Stop and insert, or if the
camera is disconnected during the recording. Closing the dialog stops capture and discards the
unsaved clip. Once inserted, the video follows the same save, share and collaboration behavior as
other embedded media.

Insert > Audio > Record Audio requests microphone access when the user selects Record. The recording
is made and converted locally and becomes embedded audio in the presentation when the user selects
Stop and insert, after ten minutes or when the microphone is disconnected; closing the dialog
discards it.

Reset to Cameo replaces editor-recorded clips with the live picture, which stays off until somebody
turns the camera on. The package writer can retain
the unused media parts when saving an existing file.

### Forms and add-in links

With a host-registered Marketplace resolver, selecting **Review add-in** sends only the
normalized public WA asset ID to that callback. The reference resolver requests
`/office-add-ins/<asset-id>` on the host's HTTPS backend, without credentials, redirects,
referrer, or document data. The endpoint receives normal request metadata. The library
makes no request itself. Resolution is off by default and hosts can pass `null` to
`setOfficeAddInMarketplaceResolver` to disable it.

Compatible task panes are off by default. When a host approves a separate HTTPS execution
origin and a user opens an installed add-in, the sandboxed frame requests the chosen pane URL.
The destination receives network metadata without a referrer. Chromium implements the
frame's credentialless setting. Other browsers may send the publisher's cookies according
to their cookie policy. The publisher page can request its own assets or services. When the
manifest permission, install review, and live editor allow it, the bridge can read bounded
selected text and replace the selection with bounded plain text. A publisher can transmit data it receives
using network access allowed by its deployment. The host must enforce CSP `frame-src` for
all pane navigations, including redirects, and assert it with `frameSrcEnforced: true` in the
runtime settings. Passing `null` to `setOfficeAddInRuntime` disables execution in that scope.

The suite reads installed add-ins from a profile-scoped IndexedDB preference store.
When IndexedDB is unavailable, the suite keeps installs in memory for this page session. Confirming
installation or an update saves the original manifest or ZIP there, keyed by product and
manifest ID. Changing profiles switches the active store. Each profile can keep up to
16 MiB of add-in files across Word, Excel and PowerPoint. Removing an add-in deletes that
record. The suite has no profile removal action. If a profile entry is removed outside the
suite, its `ooxml-suite-add-ins-<profile>` database remains until site data is cleared.
The records contain publisher-supplied manifest and package data. They stay on this
device and contain no document selections or
access tokens. Standalone library consumers default to session memory. A host can pass
`null` to `setOfficeAddInPreferences` to turn persistence off in its editor scope. Clearing
this site's browser data removes stored add-ins.

The Word, Excel and PowerPoint demos use a separate local IndexedDB database
(`ooxml-demo-add-ins`) to keep confirmed add-ins across demo reloads, with up to
16 MiB across products on the same origin. If IndexedDB is unavailable, the demo keeps records in page
memory. Remove an add-in in My Add-ins to delete it, clear the site's browser data,
or open the demo with `?addInsStorage=off` to use session-only installation.
Publisher code still requires explicit host opt-in.

Get Add-ins and My Add-ins open Office Add-ins in Word, Excel, PowerPoint and Visio.
The Store pivot is off by default. A host can use `setOfficeAddInStorefront` to enable
the Microsoft Marketplace handoff or specify its own HTTPS link. Clicking the link opens
a new tab without an opener or referrer. The destination receives the requested URL and
normal browser request metadata. The editor sends no document data and contacts the
destination only when the user clicks. Hosts can set `setOfficeAddInStorefront(editor, 'off')`
to turn it off. Admin Managed and My Add-ins use host-supplied entries and local ribbon state.
A host can instead supply catalog offers.
Selecting an offer calls the host's package reader, which may contact a destination configured
by the host to retrieve the selected package. The editor passes only a cancellation signal and
validates the returned file locally. Search filters in memory without sending a query.

The Forms dialog in Excel and PowerPoint offers a link to the Microsoft Forms site and
inserts a Microsoft Forms response URL supplied by the user. Opening the dialog and entering
a link make no request. During a PowerPoint slide show, a Forms response link offers to load
the form in an isolated frame or open it in the browser. Loading the form sends its response
URL and normal request metadata, without a referrer. Answers entered in the frame go directly
to Microsoft. Closing the dialog removes the frame. Other link actions open the chosen
destination in a new tab.

Opening Get Add-ins or My Add-ins can load bundled dialog code from the app's origin.
Choosing a file or selecting Install on a host's Store offer can load the bundled manifest
reader from the same origin. These requests carry no selected-file or document data. Local
installation starts when the user chooses an XML, JSON or ZIP file and confirms the preview.
The editor keeps the normalized manifest and SHA-256 digest in memory. Installation makes
no requests to publishers, remote icons, or schema URLs, and keeps the Office file unchanged.

### Fonts that are neither installed nor embedded

A deck often names fonts the reader does not have: Microsoft 365 cloud fonts, theme fonts such
as Aptos, or a template's display face. PowerPoint downloads those from Microsoft on demand. The
viewer does the same from Google Fonts, so the text keeps its intended look and line breaks.

- **Trigger:** opening a deck that uses such a font, when the bundled Google Fonts catalogue
  serves that family or a stand-in for it: a metric-compatible clone (for example Carlito for
  Calibri) or a measured look-alike whose widths the viewer corrects to the deck font's own
  (Aptos and Aptos Display as Gantari, Aptos Mono as Sometype Mono, Consolas as Overpass Mono,
  Comic Sans MS as Comic Relief, Garamond as EB Garamond, Impact as Anton).
- **Sent:** a request to `https://fonts.googleapis.com/css2` whose query names the families
  (and weights) the deck needs, then requests to `fonts.gstatic.com` for the font files. To save
  time, a first request is made while the deck is still opening, naming the catalogue families
  its theme, masters and first slides declare, so it can include a family the deck declares but
  does not draw; font files are only downloaded for faces actually drawn.
  Families that are installed on the device, or embedded in the deck, are never named. The
  viewer never probes Google for families its catalogue does not list, so the names of private
  or corporate fonts are not sent. Arial Narrow does not trigger an Arimo download; the viewer
  uses the locally available Liberation Sans Narrow substitute instead, when present.
- **Also covered by the same setting:** the WordArt glyph-outline download (only for warped
  WordArt in such a font) and the fonts inlined into slide image exports (including the effects
  a vector PDF export draws as pictures). The vector PDF export itself requests nothing: it
  embeds only fonts the page already holds (the deck's embedded fonts, from `data:` or `blob:`
  URLs), the files a host passes in the viewer's `fonts` option and fonts a host passes to
  `exportSlidesVectorPdf`.
- Headless PowerPoint PDF export reads slide background pictures from the process's local `blob:`
  URLs when the deck holds them in that form. The bytes stay within the export process.
- **Off or redirected:**
  - the host option `googleFonts: false` turns it off; `googleFonts: { baseUrl }` sends the
    same requests to a self-hosted mirror instead;
  - the reader can turn it off in File > Options > Trust Center (the host option, when set,
    locks that toggle);
  - in the OOXML Office suite, Settings > Fonts.

With downloads off, text uses installed, embedded or substitute fonts, so line breaks can differ
from PowerPoint. [docs/shared/font-loading.md](docs/shared/font-loading.md) describes the whole font pipeline.

### Copying slide elements

Nothing is sent over the network by Copy or Paste. Copy writes to the clipboard of the operating
system, which other programs on the device, and pages that you let read it, can read. Clipboard
history or a clipboard shared between devices, where the operating system has one switched on, can
keep or pass on what is written.

- Copied slide elements put their text (plain, HTML and RTF) and a picture of them there, for other
  applications. A random id in the HTML lets the viewer tell its own copy from a newer one.
- In browsers with web custom clipboard formats (Chrome and Edge), and unless the host sets
  `disabledFeatures: ['copyBetweenWindows']`, the elements themselves go there too, as
  `web application/x-pptx-viewer-elements+json`, so that a viewer in another window or tab can paste
  them as they are. That is on by default. It holds what the elements hold, also what is not shown:
  their alternative text, their web and mail links, and for a chart its whole workbook with every
  sheet of it.
- The name, path and properties of the presentation are not in it. The parts of an element get neutral
  names, a workbook loses its author, title and other properties, the folder it was saved in and the
  accounts of the people who commented in it (their names stay with their comments), and a picture
  loses the text, camera and location data stored in its file and any further picture behind it. When
  an element still names a folder or a file on a device, links to anything but a web or mail address,
  or holds a workbook or formulas that refer to other files, a clip or an embedded object, the format
  stays empty and other windows get the text or the picture.
- A paste reads the clipboard when that holds such elements, or when the Paste button needs it; the
  browser can ask the person first. What is read is checked like the content of a shared session, and
  names no address that would be loaded.
- Viewers of one site tell each other over a `BroadcastChannel` that something was copied, without
  saying what. Nothing is stored on the device for this.

### Linked external content

A deck can link (rather than embed) pictures, shape fills, picture bullets, 3D model posters,
audio, video and the sounds that play with animations, slide transitions and hyperlinks at an
external URL, and can insert an online video (YouTube, Vimeo) that is shown in the provider's
embed frame.

- **Trigger:** choosing **Enable Content** on the security bar of a deck with such links, as in
  Microsoft PowerPoint, or a host or Trust Center setting that allows them without asking.
- **Sent:** requests to each linked URL, which tells that server that the deck was opened.
  A linked sound is requested when it plays in the slide show. An online video frame loads the
  provider's page and whatever it loads.
- **Default:** off. Opening a deck requests none of its linked content; a security bar ("References
  to external pictures and other media have been blocked") offers Enable Content for that
  presentation. Enabling lasts until another presentation is opened and is not stored. In a
  collaboration session the linked addresses travel with the shared deck, but each participant's
  viewer requests them only after that participant chooses Enable Content; one participant's
  choice is never sent to the others. The core
  parser's own `allowExternalImages` option is off too, so `ooxml-core/pptx` used directly
  fetches nothing. [docs/shared/external-content.md](docs/shared/external-content.md)
  records PowerPoint's own default and how it was established.
- **Hyperlinks:** a link opens only when clicked, always in a new tab with `noopener` and
  `noreferrer`, whatever frame the deck names. `file:` and `ftp:` links are kept in the deck but
  never opened. Relative links (no scheme, such as `notes.html`, `/docs/` or `#part`) are kept
  but do not open either, unless the host calls `setOpenRelativeHyperlinks(true)` from
  `ooxml-ui/pptx`: they then open, when clicked, resolved against the host page's address (so
  they request a page from the host's own site), for every viewer on the page. Off by default;
  `setOpenRelativeHyperlinks(false)` turns it off again.
- **On without asking:** the host option `allowExternalContent: true` (PowerPoint's "Unblock
  automatic download of linked images" policy), or File > Options > Trust Center > "Allow
  external content", which is off by default.
- **Off without the bar:** the host option `allowExternalContent: false`. Teams presentation
  previews always block it. In the OOXML Office suite, Settings > Privacy > "Block linked
  pictures and media in presentations" passes `false` to every deck opened next.

### Collaboration: Share and Broadcast

Sessions start only when the user (or host) starts one.

- With a server URL, document updates, presence and the room name go to that WebSocket server.
- With the server field left blank, the viewer uses serverless WebRTC (`y-webrtc`). Peers find
  each other through the library's default public signaling server, `wss://y-webrtc-eu.fly.dev`,
  operated by a third party, and through public STUN servers (`stun.l.google.com`,
  `global.stun.twilio.com`) to learn their network addresses. Each session has a random 128-bit
  secret that its invitation link carries in the `#key=` fragment, which browsers never send to
  a server. The signaling server sees a SHA-256 hash of that secret (never the room name), the
  participants' IP addresses and signaling messages encrypted with the secret; document content
  then flows directly between peers, encrypted by WebRTC and by the same secret. Pass a
  `signaling` list (or `?signaling=` in a share link) to use your own server.
- Sessions within one browser use `BroadcastChannel`, which never leaves the device.
- **What the room carries:** the slides, and the bytes of the pictures, poster frames, audio,
  video, 3D models and Office objects embedded in them, so a participant who has no copy of the
  file sees the same deck.
  For a PowerPoint deck that includes the parts behind its charts, diagrams, objects, ink and
  effect sounds, such as the whole workbook of a chart. They are sent only when a participant who
  lacks them asks for them; what always goes to the room is a short list for each slide of the
  names and digests of these parts. Embedded Office files with macros are not sent.
  The same goes for the layouts the slides are on, with their masters, themes and pictures: what
  always goes to the room is the name and digests of each, and the content only when a participant
  lacks it.
  Each participant turns those bytes into its own `blob:` or `data:` URLs; no URL of one page is
  sent to another. A room holds at most 16 MiB of such files (128 KiB in a peer-to-peer room,
  whose first message to a joiner must fit a WebRTC data channel), files inserted during the session
  and those of an element pasted from another presentation included; one that does not fit is left
  out, and the participants are told it was too large to share. The media reader decodes base64 `data:`
  URLs directly. Node and Bun look up object URLs in local memory. Browsers read only `blob:`
  URLs matching the page's own origin and a single object ID, without credentials or redirects.
  Linked (external) pictures and media
  are never fetched and re-sent: the room carries only their link, and each participant's own
  Enable Content choice (or `allowExternalContent`) decides whether its browser requests it.
- **Media in the host's storage (off by default):** a host can set `storeMedia` and `loadMedia` with
  `configureCollaborationMedia`. Each new picture or media file (its bytes and type) is then handed
  to the host's `storeMedia`, and the room keeps the reference it returns, with the type and size;
  each participant's `loadMedia` receives the references found in the room. The viewer makes no
  request of its own for this: where the files go is up to the host's functions. By default a failed
  `storeMedia` falls back to room bytes. With `storage: 'host-only'` in the core or `hostMedia` on a
  viewer's borrowed collaboration session, the edit is not published until host storage succeeds;
  if it fails, new bytes do not fall back to the room. Existing room media remains readable. What an
  element pasted from another presentation brings along besides its pictures and clips, such as a
  chart's workbook, is part of the slide and travels in the room in either case. So do the parts of
  the original file, apart from its pictures and clips, when somebody lacks them, and a layout and
  its master when they have no picture.
  Omit `hostMedia` to leave viewer-managed host storage off; detaching releases that viewer's
  callbacks without removing a separate policy installed by the host in the core.

### AI assistant

The assistant is off unless the host passes an `ai` configuration. When it is on, each request goes
to the connection the host chose (its endpoint, its transport, or a model running in the page) and
carries the conversation, a deck outline or the active slide (`contextStrategy`, `'none'` turns it
off), whatever the user focused, and the results of the tools the model called. This applies in every
framework binding. `tools.enabled` limits what the model can read. Stored chats stay on the device.

### Digital signature inspection (Node only)

`inspectPptxDigitalSignatures` from `ooxml-core/pptx/signature-node` checks the revocation status
of each certificate that verified a signature value, by sending an OCSP request (the certificate's
serial number and issuer hashes) to the responder URL written in that certificate. A signature
that fails verification causes no request. The URL comes from the file, so the request goes only
to globally routable addresses, and the connection is made to the address that was checked. Pass
`{ checkRevocation: false }` to make no request; the revocation status is then `not-checked`. By
default it asks only about RSA certificates issued with an RSA key; pass `{ checkRevocation: true }`
to ask about ECDSA and other certificates too.

## Word, Excel and Visio

By default Word, Excel and Visio open, render, edit and save documents locally.

Joining or editing in an active Word collaboration room shares the document's bibliography source
list and citation style, including author names, titles and any other fields in the list, with
peers over the configured room connection. A hosted room may retain the list with its document
state. Omit the collaboration configuration or leave the room to keep future edits local.

- linked (external) pictures are not fetched, except in Word and Excel when the host allows it (above; Word and Excel download them on open, so this is
  stricter than those applications; see
  [docs/shared/external-content.md](docs/shared/external-content.md));
- mail bodies (`ooxml-core/email`) load nothing: `exportEmailPdf` prints only pictures the
  message carries (`cid:` and `data:`), background pictures included, adds attached files (with
  `appendAttachments`) without fetching what they link to, and `exportEmailHtml` removes remote pictures, style
  sheet URLs, scripts, forms and frames and writes a Content Security Policy that blocks every
  request, so opening or printing its document contacts no server;
- external workbook links, Visio data record sets and linked chart data are kept but never
  refreshed; Excel web queries and `WEBSERVICE` are not evaluated (the editor passes no
  `WEBSERVICE` provider, so the formula keeps a value saved with the file or shows `#NAME?`);
- fonts come from the device, the file and the font files the host passes in `fonts` (below),
  unless the host sets `googleFonts` (below);
- workers and application code are loaded from the page's own origin. Selecting Word's Design
  tab loads the gallery code and built-in presets. Creating a Word document can also load those
  assets if the host has supplied a saved built-in effect preference. Browsing for or saving a `.thmx` file
  loads the theme codec. These requests carry only application asset URLs. Theme files are read
  and saved locally. The document remains open if a Design asset cannot load offline.
  Opening or inserting a TIFF
  picture in Visio can load its bundled decoder on demand. The request carries no picture bytes
  or filename. If the decoder is unavailable offline, the drawing still opens and the TIFF is
  omitted from the preview. Rendering or editing Office Math can load bundled equation code from
  the same origin. These requests carry only the application asset URL. The file still opens and
  retains its equations if that code is unavailable.
- Exporting a Word document to PDF in the browser can load the bundled writer and image encoder
  from the application's own origin. These requests carry the application asset URLs and standard
  browser metadata. Document bytes and font names stay local. Leaving PDF export unused skips
  these requests. If the writer is unavailable offline, the export reports the failure.
- Word can load its bundled US English hyphenation patterns from the app's own origin when it
  paginates a modern document with automatic hyphenation enabled. The request carries the asset
  URL and standard browser metadata. Layout > Hyphenation > None skips the request. If the asset
  is unavailable offline, pagination uses the built-in hyphenation fallback.
- Loading a Visio drawing with an embedded workbook chart or an admitted metafile can request
  the corresponding bundled reader from the app's own origin. Excel loads its bundled XPath
  code when a workbook contains FILTERXML or the formula is entered, including in a conditional
  formatting rule. These requests send the asset URL and standard browser metadata. Drawings and
  workbooks without those features skip the requests. If the assets are unavailable offline, the
  drawing reports an unsupported preview or the formula returns an error. File contents stay local.
- Saving an e-mail as PDF loads the bundled metafile decoder from the app's own origin when the
  message holds an EMF or WMF picture. The request sends the asset URL and standard browser
  metadata; the message stays local. A message without such pictures skips it. If the decoder is
  unavailable offline, the PDF shows the description of the picture.
- The first Visio edit in a worker loads its editing module from the application's own origin.
  Rendering an admitted metafile after the edit can load the bundled decoder described above.
  Both requests carry only application asset URLs and standard browser metadata. A read-only
  viewer skips the editing module. Editing requires the local application assets to be available.
- Selecting a local stencil file or running a Visio stencil authoring command loads its bundled
  translations, editing code and worker from the application's own origin as needed. Those
  requests carry only the application asset URLs. The Shapes pane menus are in the app bundle.
  Stencil files and My Shapes stay in session memory. Save Stencil writes a local download.
  Hosts can omit the Shapes pane, and leaving the stencil commands unused makes no stencil
  asset requests. If an asset is unavailable offline, the command reports the failure.
- Running Word's Mailings commands loads editor code on demand from the app's origin. The bundled
  envelope and label tools, the prompt resolver and the XLSX recipient reader also load when used.
  Choosing a local recipient file loads a same-origin parser worker where supported. These requests carry no
  file name, recipient data or document bytes. Hosts can disable Mailings with the editor's
  read-only setting or by disabling editing in its customization. Use the app's cached files
  offline. If workers are unavailable or blocked by the host's `worker-src` policy, the editor
  reads the file locally on the page. Recipient lists and selections stay in memory. The editor
  calls a host's `mailMergeDataSource.read()` only after **Use host recipients**, and the host controls any
  requests it makes. In the Office suite, **Edit Individual Documents** creates a new local
  profile document containing the merged text. It uses the suite's existing document storage.
  **Labels > New Document** uses the same local document flow. Mail merge prompt answers stay in
  memory until the merge ends. **Send Email Messages** sends no network requests from the editor.
  When the user confirms **Send messages**, an optional `emailProvider.send()` receives each
  recipient address, subject, text or HTML body, and any selected DOCX attachment bytes. The host
  chooses the provider's destination and controls its requests. Provider errors stop delivery.
  Without a provider, each draft link hands its recipient, subject and plain-text body to the local
  mail app when explicitly opened. The mail app controls whether and where the draft is sent.
  Set `emailProvider` to `false` to disable both delivery and drafts.
- Excel requests the selected non-English language file from the app's own origin when the
  user or host selects that display language. English is built in and is used until the file
  loads, or whenever it is unavailable. Excel also loads bundled chart and PivotTable dialog
  code from that origin when the associated controls are used. These requests send only the
  asset URL and standard browser request metadata. Keep `locale` at `en` to skip language
  requests, and leave a dialog or pane unopened to skip its request.
- Excel's Picture Format and Shape Format load bundled editing code and galleries from the app's
  own origin as the controls are used. Confirming Compress Pictures also loads a same-origin
  worker and sends the picture bytes to that worker on the device. The requests carry only asset
  URLs and standard browser metadata. Hosts can hide the ribbon actions or disable editing.
  If the worker cannot load offline or the host blocks it, compression leaves the picture intact.

**Fonts, when the host or the reader turns them on.** `<docx-editor>`, `<xlsx-editor>` and
`<visio-viewer>` take the same `googleFonts` value as PowerPoint, but unset leaves it to the
reader's File > Options > Trust Center toggle "Download fonts that are not installed or embedded",
which is off by default (a host value locks the toggle). With
`{ baseUrl: 'https://fonts.googleapis.com/css2' }` (or a self-hosted mirror) they send the same
requests PowerPoint does, from the same shared code (`ooxml-core/text`, `src/ui/src/fonts`): the
public catalogue families (or metric-compatible clones such as Carlito for Calibri) the file
declares (theme, styles, font table) and the device lacks, then the font files for the faces it
draws. Visio draws a font found nowhere in Calibri, so `<visio-viewer>` also asks for Carlito, the clone of
Calibri, when a drawing names such a font and the device has no Calibri; the request does not name that font. When downloads are enabled, choosing a new theme or font scheme in Word can cause the same
requests during editing. The file, its text and the names of fonts outside Google's public
catalogue are never sent. `false` or an invalid `baseUrl` sends nothing.

**Host font files.** The `fonts` option of `<docx-editor>`, `<xlsx-editor>`, `<visio-viewer>` and
every PowerPoint binding (unset by default, so it registers nothing) adds the font files the host
supplies to the editor's page. Byte entries (`{ family, data }`), `data:` and `blob:` URLs and
`FontFace` objects make no request; a `{ family, src }` entry with an `http(s):` URL is fetched
by the browser from the server the host names, when the option is set (and again by a print frame
while it prints, and by Visio's edit worker for each edit, usually from the HTTP cache). Nothing is sent to anyone else and nothing is kept on the device: the faces leave
the page when the option changes or the editor is removed. Word's, PowerPoint's and Visio's PDF
exports embed the byte and local URL entries in the PDF the user saves. Every product's webfont
lookup skips the families the option names from the moment it is set, whether or not their files
have loaded yet (or ever load), so a family the host supplies is not requested from Google Fonts.
A URL that cannot be reached offline leaves its family on the fallback font.
Pass bytes instead of a URL to avoid the request.

**Word Quick Parts, Signature Line and Online Video.** None of these makes a network request by
default. Building blocks saved with Insert > Quick Parts go to the open document's own glossary
part (`word/glossary/document.xml`) and travel with the file, or, when the host sets
`buildingBlocksStore`, to that host store (see "Data kept on the device"). Insert > Online Video is
hidden until the host sets `onlineVideoHosts` on `<docx-editor>` to the video sites it allows; it
then accepts only an `https` embed code or address on one of those hosts, draws a local poster
and writes the iframe markup into the file (`wp15:webVideoPr`). The editor never loads the
address; a program that later plays the video (Word does) contacts that site.

**Word and Excel @mentions.** Off unless the host sets `customization.people`. When it is set, typing `@` in a
comment or reply box passes the words typed after the `@` (lower-cased, after a short pause; a search also runs when the
caret moves into an existing `@` token), and nothing from the document or workbook, to the
host's `search` function, which owns any request, sign-in and destination. The editor makes no
request itself, bounds and sanitises what the provider returns (an avatar address is not loaded)
and, in Excel, writes the picked person's display name, `userId` and `providerId` into the saved
comment and `xl/persons/person.xml`. Word writes the display name and, when the provider gives a mail
address, a `mailto:` link to it into the comment, which in a shared document reaches the others in the
room. Without a provider `@` is plain text.

**Word Online Video search.** Off unless the host sets `onlineVideoSearch`. When it is set, the
dialog shows a search box; pressing Search sends only the words typed there, and the editor's
language, to the host's provider. Nothing from the document is sent. Results whose address is not
on an `onlineVideoHosts` site are not listed. Each listed result's thumbnail is loaded by the
browser from the `https` address the provider returned (no referrer). The optional
`createYouTubeVideoSearch({ apiKey })` adapter sends the query, the host's API key and the
language to `https://www.googleapis.com/youtube/v3/search` (credentials omitted, no referrer),
and its thumbnails come from YouTube's image servers. A failed or offline search says the search
is not available and changes nothing.

**Word digital signatures (Sign).** Off unless the host sets `documentSigner`. Signing makes no
network request of its own: the editor saves the document, builds the XML signature and asks the
host's `sign(bytes)` to sign the canonical `SignedInfo` (digests of the document, not its text),
so where those bytes go is the host's choice (Web Crypto in the page, a token, a server). The
library never reads a certificate store or a private key. The signed file carries the signer's
certificate, the signing time, the name typed or picture chosen for the signature line and any
comments; it is not sent anywhere by the editor. An online video already
in a document is kept as it is: its iframe is not checked against the allow-list, and the editor
never loads it.

**Sharing a workbook or drawing (Excel and Visio).** Nothing is shared until the user starts or
joins a session (Share, or File > Share) or the host sets the editor's `collaboration` property;
Word's Share works the same way, with the Word-specific content described above.

- **Without a server** (the Share dialog's default) the session runs over `BroadcastChannel`
  between tabs and windows of the same browser and origin; nothing leaves the device.
- **With a server** (typed in the Share dialog or passed as `serverUrl`) the room name, the
  `authToken` (as the `token` query parameter), every change and each participant's presence go
  to that y-websocket compatible server, which can keep the room. Presence is the display name
  and colour, plus the selected sheet and range in Excel, or the page, pointer position and
  selected shape ids in Visio. A host can pass its own `provider` or `session` instead, which
  decides the destination, or `webrtc` with its own `y-webrtc` install: without a `signaling`
  list that uses y-webrtc's default public signaling servers, so pass `signaling` to keep it on
  your own.
- **What the room carries:** Excel shares cell values, formulas and formats, sheets, defined
  names, comments and replies, conditional formats, data validation, hyperlinks, tables,
  charts, PivotTables with their cached source data (up to 4 Mi characters each), slicers, ink,
  shapes, text boxes and groups with their text, the texts of SmartArt, form controls with the names
  of their linked cells, the theme, cell styles and calculation settings, custom views with their
  names, and the bytes of pictures in cells, on the sheet, behind it, in headers and footers, in
  groups and in shape fills (up to 4 MB each). Sharing an Excel workbook also sends the full
  contents and names of supported embedded XLSX, DOCX, PPTX and VSDX files (up to 16 MiB each)
  and their preview pictures (up to 4 MiB each) to the same room. Even an object shown as an
  icon includes the file. Earlier versions can remain in the room after editing or deleting
  the object. Parts the editor does not map and the macros and links of shapes and buttons
  stay on each participant's device. Visio
  shares the drawing's pages, shapes, connectors and masters, and the bytes of its media parts
  (pictures), so a participant without the file sees the same drawing. In Visio the room's owner
  can also hand the drawing to the host's `onWriteBack` callback, which decides where it goes.
- **Off:** Stop sharing in the Share dialog, or set `collaboration` to `null`; the open copy stays
  on the device.

Hyperlinks and in-product help links open only when the reader follows them.

## VBA macros (`ooxml-core/vba`, `ooxml-ui/vba/host`)

The suite stores macro-enabled files in the same per-profile IndexedDB document library as its
other Office files. Saving keeps VBA source in the document package. Enable Content grants consent
for the open document session only. Hosts can set `disable-macros` on embedded editors to turn off
the VBA interface and execution. With `customization.activeContent.fileOrigin: 'internet'` a host marks
a file as from the internet, and its macros cannot be enabled. Neither the consent nor the origin
is stored.

Reading, listing and editing a document's VBA project (`ooxml-core/vba`) happens in memory and
makes no request. Running a macro makes none either:

- The macro runs in a Worker that interprets VBA (no `eval`, no generated JavaScript). In a
  browser, `ooxml-ui/vba/host` starts that Worker inside a hidden frame with `sandbox="allow-scripts"`
  (an opaque origin: no access to the page, its cookies or its storage) whose own Content Security
  Policy is `default-src 'none'; connect-src 'none'` with only its bootstrap script and a `blob:`
  Worker allowed. The Worker script is passed to the frame as text and started from a `blob:`
  URL, so nothing is downloaded, and any `fetch`, WebSocket or import the Worker tried would be
  refused by that policy.
- The run host grants a macro no files, environment or COM classes: `Shell`, `Declare`, file
  statements (`Open`, `Kill`, `Dir`), `CreateObject` of anything but the in-memory
  `Scripting.Dictionary` and `VBScript.RegExp`, and the network raise the run-time error VBA
  gives. A macro reaches only the host objects the product hands it, member by member, and the
  dialogs (`MsgBox`, `InputBox`) and Immediate window output the page shows. That surface can read
  the current document's supported text or cell values. In editable, non-collaborative documents,
  it can change Excel cell values or inline text in Word. Those edits are saved through the
  usual document save and recovery paths.
- Nothing is kept on the device: module variables live in the Worker for the session and are
  gone when it ends or is stopped. Saving the edited project is the product's normal save.

The site and desktop policies (`scripts/checks/csp.mjs`, `desktop/src-tauri/tauri.conf.json`)
allow the sandbox frame's bootstrap script by its SHA-256 hash, because a `srcdoc` frame inherits
the page's policy; the hash allows that one script and nothing else. A host with its own policy
adds `VBA_SANDBOX_SCRIPT_HASH` to `script-src` and `blob:` to `worker-src`.

## Teams (`ooxml-core/teams`, `ooxml-ui/teams`, the `openteams-*` packages)

- **Sync and signaling:** chat, presence and session data go only to the `syncUrl` and
  `signalingUrl` the host or the user configures. Local mode stays in the browser
  (`BroadcastChannel`). The reference server in `viewers/teams/server` makes no outbound calls.
- **Calls:** without an `iceServers` setting, calls use Google's public STUN server
  `stun:stun.l.google.com:19302`, which learns each participant's IP address. Set `iceServers`
  to your own STUN/TURN servers, or to `[]` to use none. Audio and video flow between peers or
  through the TURN server you configure.
- **Call signaling:** offers, answers and network candidates (which carry each participant's IP
  addresses) go through the `signalingUrl` server to the other people in the call. With accounts the
  reference server relays them only between signed-in users speaking as themselves, and a private
  chat's call only between that chat's members; a server with only `authorizeSync` relays none.
- **Website tabs:** a website tab loads the URL a member added, in a frame, for everyone who
  opens it. A host's Content Security Policy decides which sites may be framed: the OOXML Office
  suite frames none, so there the tab offers "Open externally", which opens the site in a new
  browser tab.
- **Create workbook:** choosing this command can load the Excel engine from the app's own origin.
  The request carries only the asset URL and standard browser metadata. The app creates the file
  locally and uses the configured storage to share it. Leave the command unused to skip the asset
  request. If the engine is unavailable offline, the command reports the failure before sharing.

## OOXML Office suite (`viewers/office-suite`, the GitHub Pages site and the desktop app)

The suite uses the editors above, so their sections apply. In addition:

- **Start page.** The artwork ships with the page. Only choosing **GitHub** opens
  `github.com/ChristopherVR/ooxml` in a new tab. The link sends no referrer or document data.
- **Editor downloads.** In the web app, opening a page, editor or tool loads its scripts
  from the site serving Office. Helpers that always load together share a request. These
  requests are automatic and contain asset paths, with no file names from your library
  or document content. The installed app can reuse cached files offline. The desktop app
  ships these scripts locally.
- **Local files and templates.** The start screen and Home use the same file picker. Office
  builds templates and converts supported imports on this device. **Try a sample project**
  builds the checked examples after confirmation. The project uses the same local file
  and project storage as your own work. For formats that need a
  conversion, Office shows the destination name and warnings before storing the converted
  copy in the profile's library. **Preview converted text** reads the proposed copy in a
  local worker. It receives only the file type and converted bytes. Cancelling stops the
  worker and discards that conversion. **Make a copy** includes
  unsaved edits in a separate local file without linking it to the source's cloud storage.
  **Download ZIP** exports the selected files, including open edits, into one local download.
  It adds no project memberships, chat history or cloud connection records to the archive.
- **Import project ZIP.** A dedicated worker reads the chosen ZIP on this device. It returns
  file names, types and bytes for review and stops when finished or cancelled. Confirming
  creates local copies of the checked files with fresh IDs and a new project. The app adds
  no cloud connection, version history from the source or sharing permissions. The copies
  retain information inside the Office files themselves, such as comments and author names.
  Choosing **Compare with saved project** checks names, sizes and SHA-256 digests against that
  project's saved files in this profile. The comparison uses local copies of connected files.
  **Compare text** (**Compare text and data** for a presentation) gives a local worker the file type and the two sets of document bytes. It
  stops when you leave the comparison. Office sends nothing to an assistant or storage provider
  for this check and stores no comparison history, digests, extracted text or chart values.
- **Search inside saved files.** File name search uses local metadata. Selecting the content
  option reads the last saved bytes of files in the current collection, including local copies
  of connected files. A worker searches those bytes on the device. It receives the search text,
  file type and bytes, with no cloud credentials or folder handles. Office keeps no content
  index or query history. The worker can reuse its loaded code for 20 seconds after a scan.
  **Preview saved file** reads the same kind of local copy on request, one file at a time.
  Closing the preview stops its worker. Opening a result follows the usual editor and
  connected-file settings.
- **Find in attachments.** A search you start from a local reply uses the same on-device
  reader. Office checks the ID and saved revision of each file attached to that reply.
  It skips missing or changed versions. The search does not call an assistant provider,
  send a message, read the current Teams channel or add the phrase to chat history.
- **One script policy for the whole site:** the GitHub Pages origin is shared with other project
  sites, so every published page (the suite, its 404 page, every viewer's documentation and demos)
  and the desktop app carry the same Content Security Policy from `scripts/checks/csp.mjs`: script only
  from the site itself, never inline, and frames only from the site and the online-video players
  (`www.youtube.com`, `player.vimeo.com`). The Pages build fails on a page without it.
- **Fonts:** Settings > Fonts chooses Google Fonts (the default), your own font server, or no
  downloads, for PowerPoint, Word, Excel and Visio alike. The policy allows only Google's two
  font hosts; a deployment that uses its own font server adds that server to it.
- **AI assistant:** off the network by default (the shipped `ai-config.json` selects the offline
  assistant). When the user or the deployment's policy selects a provider, the prompt, the
  conversation and the document context it needs are sent to that provider, under the
  provider's own terms. **Ask about files** prepares a private draft with the selected files.
  You can change the list before sending. Being part of a project never attaches a file by itself.
  When you attach a project (**Ask about this project**, the Attach menu or `@`), each request reads
  the files the project has at that moment and sends their text, or the parts that share words with
  your question when they do not all fit; the comparison runs on the device. What you select in the
  open file is sent as part of a request only while that file is attached, and the chip above the
  message shows it and removes it. Local chat history keeps the selected words with the question. Local chat history keeps references to attached files so you can reopen them. The context
  can include Word text, paragraph styles and table positions, workbook cell values, displayed
  numbers and formulas, slide text, table cells and cached chart values, and Visio shape
  information from attached files. The suite's attachment reader skips hidden slides and objects,
  slide notes and binary media. It does not open chart workbooks. Hidden and very hidden workbook
  sheets and cells in hidden rows and columns are left out unless the deployment sets
  `context.includeHidden`. Reviewing a new draft renders it on the device without another model
  request. Keys stay in this tab's session storage only and are cleared when it
  closes; keys an earlier version remembered in localStorage are deleted when the app loads. A
  saved model is used only while the policy still allows its provider. See
  [docs/suite/ai-config.md](docs/suite/ai-config.md).
- **OneDrive:** off unless the host configures it. Files and the access token then go to
  Microsoft Graph. See [docs/suite/onedrive-integration.md](docs/suite/onedrive-integration.md).
- **OneDrive live changes** (the suite and the standalone Word, Excel, PowerPoint and Visio editors):
  off unless the host sets `live` on its OneDrive connection. While a file is open the editor then
  - asks Microsoft Graph for a notification address of the file's drive and opens a WebSocket to
    the Microsoft host in that address. It sends only what keeps the connection alive; the answer
    says that something in the drive changed. The address is a secret of the signed-in user and is
    not stored. `live: { notifications: false }` leaves this connection out;
  - asks Microsoft Graph for the file's revision, after a notification or about every 15 seconds
    without one (`pollMs`; less often in a hidden tab), and downloads the file when its content changed;
  - **saves your edits to the file by itself**, shortly after you make them.

  The AutoSave switch in the editor stops all of this for the open document. Offline, the editor
  keeps the edits and tries again. The suite's library on this device then also keeps the versions
  that arrive, at most one in ten minutes in Version history.
  The product demos on the project site turn it on for a file you open there after signing in to OneDrive.

- **Shared AI chats:** sync over the configured collaboration or Teams server, otherwise stay in
  this browser. The room, and so the sync server, receives each request's text, each reply's
  text as shown (which can quote attached files), the model's label, the names and kinds of
  attached files and the number of edits and new files a reply proposed. The files themselves,
  the reply's raw text, the proposed edits with their before-and-after text, and file ids stay on
  the asker's device. When the deployment's `ai-config.json` sets `collaboration.credentialsUrl`
  (off by default), the suite sends a `GET` with the user's cookies to that URL right before a
  shared chat connects, and again before each reconnect or once the token expires, to get a
  short-lived token for the sync server. No document or chat content is sent, and the token is
  kept in memory only. Leave the field empty to turn the request off; a sync server that needs a
  token then cannot be used.
- **Sample files:** the gallery at `samples/` is a static page that shows thumbnails from the
  site itself. Choosing "Open in Word" (or Excel, PowerPoint, Visio) there opens the suite with
  `?sample=<id>` in the address; only then does the suite fetch `samples/manifest.json` and that
  one sample file, both from its own origin, and add a copy to the library in this browser, as
  with any opened file. Nothing is sent, the id can only select a file the manifest lists, the
  file is opened only when it has the size and SHA-256 the manifest records, and no sample is
  fetched without that parameter. Offline, or for an id the manifest does not list, a notice says
  so and the workspace opens as usual. There is no setting for it because nothing happens until
  the user follows such a link. The desktop app does not bundle the samples or link to them.
- **Updates:** the service worker registers a few seconds after the page has loaded; from then
  the app checks its own origin for a new `sw.js` at
  start, on focus and hourly. The service worker caches only the app's own files, and serves a
  saved copy only while it matches the SHA-256 the build recorded for it; a copy that does not is
  deleted and fetched again from the site. A new version saves the shell and the workspace's
  startup code when it installs, copying any file whose bytes an earlier version already saved
  instead of downloading it again, and installs only when every file it needs matches; otherwise
  it tries again at the next check. Every other file (an editor, a language, a dialog) is saved
  the first time a window loads it, also only when it matches its recorded hash, so an editor
  opened once opens offline too. When the worker starts, the page passes it the addresses of the
  resources it already loaded (a message inside the browser, never sent anywhere); the worker
  saves those that are the app's own files, so they open offline as well. After an update, the previous version's files stay cached for windows still
  running it and are deleted once none is. Each version's cache also keeps its file list and an
  anonymous marker per window it served (a hash of the browser's window id), so a later version
  can tell which saved files those windows may use. The shell's script and style tags carry
  subresource integrity. The start screen loads one stylesheet from the same site. Opening
  the workspace requests a second one alongside its scripts. Both are cached at installation
  so a first visit to the workspace can happen offline.
- **Assistant policy:** the suite fetches its own `ai-config.json` once per page load, while the
  workspace loads, and gives up after five seconds (the assistant then stays off). It keeps
  whether the assistant was on in localStorage (`ooxml-suite-ai`, `on` or `off`) only to show or
  hide the assistant's buttons on the next first paint; the policy itself is never stored, and
  the assistant waits for the fetched policy before it does anything.
- **Desktop:** the Tauri shell has no updater, telemetry or plugins. It reads and writes the
  files the user opens, and lists the file names inside a folder the user connects so they can be
  found; nothing is sent. Its window only shows the bundled app: a web or `mailto:` link the user
  follows opens in the system's default browser or mail client, and other destinations (another
  site in the window, `file:` addresses, new in-app windows) are refused. The operating system's
  WebView (WebView2, WKWebView) may send its vendor's own diagnostics under the operating
  system's settings.

## MCP servers (`mcp/` and the viewers' MCP packages)

The MCP servers read and write files under the configured root and answer over stdio. The servers
make no model requests. Their client decides which tool results it sends to a model. Getting a
workflow prompt or guide reads no documents. `--read-only` exposes only read tools. A read can
still return file content, including cached chart values. The servers reject UNC paths supplied
to tools before filesystem access. Use a local root to avoid accessing network storage. The Excel tools refuse
formulas that would make Excel or another spreadsheet application fetch data, open links or call
an AI service when the workbook is opened (see [docs/shared/mcp.md](docs/shared/mcp.md)).

## Data kept on the device

Nothing below is sent anywhere by this code. Clearing the site's data removes it.

- **PowerPoint:** autosave and recovery snapshots, the session, presenter and audience state in
  IndexedDB (`pptx-viewer-autosave`, `pptx-viewer-session`, `pptx-viewer-presentation`,
  `pptx-viewer-audience`). Local snapshots can include the existing tab identifier so only that
  session automatically reopens them. With local AutoRecover on, a remembered presentation
  can include changes made while the remaining slides load or after a load fails, including
  unfinished text, speaker notes, changed slides and document properties. These changes share
  the original's per-tab record in `pptx-viewer-session`. Records older than 24 hours are
  ignored. Clearing cached files removes this tab's local record. The editor skips these extra
  writes for host storage, password-protected presentations and files with macros.
  A remembered deck records whether it came from recovery
  so saves keep the original separate. A host that sets the viewer's `presenterSession` option takes over the
  audience-window hand-off: the deck bytes go to its `storeDeck` hook instead of
  `pptx-viewer-presentation`, and the presenter's slide-show state (slide, pointer, blackout, ink,
  captions) goes over its `channel` instead of `BroadcastChannel`. The viewer sends no request of
  its own for it; where the host carries the data is the host's choice. Preferences, including
  Trust Center choices, are kept in localStorage
  (`pptx-viewer-prefs`). Draw saves pen type, colour and thickness there when a user adds or
  removes a preset. The camera picked for a Cameo is there too. A host can use `configurePptxDraw`
  with its own `penPreferences` reader and writer to redirect persistence or keep presets in memory. File > Account > Storage & Privacy
  shows and clears the built-in preferences. Fonts the
  user adds under File > Options > Custom fonts, and the files a host passes in `fonts` in any
  product, are kept for the session only, in the page's font set.
- **PowerPoint read comments:** which comments of other people were already read, so that only new
  ones are marked as unread. For each comment IndexedDB keeps two short codes and the day each was
  last seen (`ooxml-comment-read`, store `read`; in the suite one database per profile,
  `ooxml-suite-comment-read-<profile id>`). The codes are hashes of the author's name and of when the
  comment was written, one of them with the words that were read, so that an edited comment is marked
  again. No name, comment text, file name or document is kept, but a code is not anonymous: someone
  who knows an author and an exact time, and can guess the words, can work it out. At most 20,000
  codes are kept, and one not seen for 180 days is dropped. Other tabs of the same site are told
  which codes were added (`BroadcastChannel`; no network request). It is on by default. File > Options >
  Advanced > Comments has a switch that turns remembering off and deletes what was kept, and File >
  Account > Storage & Privacy clears it with the other local data. If the browser blocks IndexedDB,
  it lasts until the page closes. Nothing is written into the presentation, shared with others in a
  session or sent anywhere. A host can turn it off (`comments.readState.enabled: false`) or keep it
  itself (`comments.readState.provider`): the provider then receives the codes, and nothing is
  stored on the device.
- **PowerPoint slides changed by others:** in a shared session only, which slides were already seen,
  so that slides others changed since are marked. The same store and limits as read comments hold,
  per slide, a few short codes: hashes of the room's address and name, the slide's id and what the
  slide held (its objects, notes and settings). No slide content, file name or name of a person is
  kept, and nothing is sent anywhere; as with comments, someone who knows the room and can guess a
  slide's content can work a code out. It is on by default. The "remember what I have read" switch of
  File > Options > Advanced > Comments covers it too, and File > Account > Storage & Privacy clears
  it. So that Show Changes can say who changed a slide, a participant who may edit also writes the
  display name they joined with, and a hash of the changed slide, into the shared room (map
  `pptx:changes`), where everybody in the session can read it; nothing is written into the
  presentation. A host turns marks, storage and that name off with `slideChanges.enabled: false`,
  or keeps the codes itself with `slideChanges.provider`.
- **VBA macros:** nothing. A running macro's state stays in its Worker and ends with it.
- **Accessibility options:** File > Options > Accessibility of Word, Excel and Visio keeps its
  switches (background check, sounds, ScreenTips, motion, focus outline and what is read with a
  cell) in localStorage under `ooxml.accessibility`, one set for the three apps on this site. Reset
  all options restores the defaults. The background check runs in the page and its sounds are made
  there: neither sends a request.
- **User name:** the name in File > Options (and in Visio, File > Account) is kept with the avatar
  colour and initials in localStorage under `ooxml-office-profile`, one profile for every Office app
  on this site. New comments and tracked changes are written into the document with it, and a shared
  session the user joins shows it to the others. In the suite, a profile without a name of its own
  uses the display name of the account the user signed in to (OneDrive, or the host's cloud place)
  while that session lasts; neither that name nor the account's address is stored. PowerPoint no
  longer keeps a copy of the name in its own options. A host that sets the author name itself
  (`author-name`, `review-author`) is not overridden.
- **Word and Excel Quick Access Toolbar:** File > Options saves the selected command IDs, order,
  position and display settings in localStorage (`ooxml.docx.quickAccessToolbar` and
  `ooxml.xlsx.quickAccessToolbar`). Reset all options restores the default toolbar.
- **Customize Ribbon:** File > Options > Customize Ribbon keeps the user's ribbon in localStorage:
  the order of the tabs, the names the user typed for tabs and groups, and in Word and Excel the
  hidden command IDs, the order of groups and commands and the tabs and groups the user made. The
  keys are `ooxml.docx.ribbonLayout`, `ooxml.xlsx.ribbonLayout` and `ooxml.visio.ribbonLayout`;
  PowerPoint keeps it with its other options. Reset all customizations clears it. If
  the host blocks localStorage, the layout lasts until the page closes. Export layout writes a
  file on the device and Import layout reads one the user picks; neither is sent anywhere.
- **Word custom labels:** Mailings > Labels > New Label saves each custom label's name and sheet
  dimensions (margins, pitches, label size, number across and down, page size) in localStorage
  (`ooxml.docx.customLabels`). Delete label removes one. No label text or recipient data is kept. If
  the host blocks localStorage, custom labels last until the page closes.
- **Word, Excel, Visio:** small preferences in localStorage (view options, custom lists, saved
  shapes, Excel's Error Checking rules in `ooxml.xlsx.errorCheckingRules`), including the Trust
  Center font-download choice (`ooxml.docx.allowFontDownloads`, `ooxml.xlsx.allowFontDownloads`,
  and `allowFontDownloads` in Visio's `ooxml-visio-options`).
  Excel's custom lists are in `ooxml.xlsx.customLists`. A host that passes
  `customization.customLists` supplies and stores them itself: that key is then neither read nor
  written, and the host's `save` receives the lists. The editor makes no request for them.
- **Data options:** File > Options > Data keeps Excel's CSV conversion and warning switches in
  `ooxml.xlsx.csvImport` and Word's mail merge CSV separator in `ooxml.docx.recipientCsvDelimiter`.
  Visio remembers whether to open the External Data window after import in `ooxml-visio-options`.
  Reset all options restores the defaults. These preferences contain no file or imported data.
- **Proofing:** AutoCorrect runs locally. Word and Excel keep these settings in the editor for
  the session. Visio remembers spelling and AutoCorrect choices in `ooxml-visio-options` as
  booleans. Browser spell checking follows the browser's own settings and can be switched off
  under File > Options > Proofing. The same switch stops the checks of a host's proofing services
  while you type.
- **Word, Excel and Visio AutoRecover:** off by default. File > Options > Save turns on recovery
  copies and sets the interval. Word and Excel remember the choice and interval in localStorage
  (`ooxml.docx.recoveryOptions` and `ooxml.xlsx.recoveryOptions`). Visio uses `ooxml-visio-options`.
  An open named file with unsaved edits is copied at that interval and when the page is hidden.
  In standalone editors, IndexedDB stores the Office file bytes, the file name, the time
  and whether the original must be kept separately; for Word and Excel also the file as it was opened
  or last saved, so that a restored copy can be combined with a newer version
  (`ooxml-docx-recovery` and `ooxml-xlsx-recovery`, store `files`, or `ooxml-visio-recovery`, store
  `drawings`). Reopening the file offers the copy back. Saving or discarding it deletes it.
  Turning off the setting stops new copies. Excel skips password-protected workbooks. A host can
  redirect recovery through `storage.readRecovery`, `storage.writeRecovery` and
  `storage.clearRecovery`. The suite stores the copies locally in the profile's document library
  database (`recovery` store), keyed by document ID with the source revision. Saving clears
  only the recovery version the editor wrote or restored. Copies kept for later survive a
  replacement and open separately if the source revision changed. Removing the library file
  removes its recovery copy. Recovery makes no network requests.
- **Teams:** chat snapshots, read state, drafts, presence and follows in the storage the host
  provides; the server configuration in localStorage. Session tokens are kept in memory only.
- **Word document design:** Set as Default writes the document theme palette and names, font
  names, a built-in effect choice and paragraph spacing to the host's preference store.
  Saving or deleting a custom colour or font scheme updates the names, colour values and font
  names stored through the host's optional `wordDesignPreferences.schemes`. Word reads saved
  schemes when you open the Colors or Fonts gallery. Embedders enable persistence by assigning
  `wordDesignPreferences` and disable it by clearing that property. The suite enables it by default
  and stores values per profile on this device in localStorage under
  `ooxml-suite-word-design-<profile id>` and `ooxml-suite-word-design-<profile id>-schemes`.
  Turn off Remember my Word design in suite Settings > General to stop reading and writing both.
  Nothing is sent.
- **Word shared building blocks:** when the host sets `buildingBlocksStore`, Save Selection to
  Quick Part Gallery can save an entry (its name, gallery, category, description and the saved
  text and formatting) to that store, and the Organizer reads and deletes them. The suite keeps
  them per profile on this device in IndexedDB (`ooxml-suite-building-blocks-<profile id>`, one
  record); deleting an entry in the Organizer removes it, and clearing the site's data removes
  all. Without IndexedDB the entries last until the page closes. Nothing is sent.
- **Word drawing layout:** Wrap Text > Set as Default Layout stores one wrap choice per drawing
  kind under `ooxml-word-drawing-wrap.picture` and `ooxml-word-drawing-wrap.shape` in localStorage.
  Word reads the choice when inserting pictures or drawing shapes. The device stores only the
  explicitly selected wrap choice. Clear these keys to reset the defaults. If the host blocks
  localStorage, the choice lasts until the page closes.
  Arrange commands may load bundled editor code from the app's origin when invoked. These asset
  requests carry no drawing or document data.
- **Suite:** the document library, attachments, versions and chat history in IndexedDB per
  profile. The library database (`ooxml-suite-documents`, or `ooxml-suite-documents-<profile id>`)
  keeps each document's bytes in `documents`, with an index built from them, `info` (since
  version 3): each document's name, type, size, revision, modified time, embedding parent,
  source address and, for a connected document, its provider identity and save state, so the
  file list loads without reading any document. Opening a library written by an earlier version
  builds the index once, on this device, and drops version 2's `cloud` index, which it replaces;
  removing a document removes its index entry.
  Opening a supported embedded Office document from a Visio shape saves pending drawing edits
  locally and uses the same attachment record as the Embedded documents menu. Saving the
  attachment updates the parent drawing and follows its existing connected-file sync settings.
  A document that you open from a file on disk, or save with **Save as**, keeps a link to that file
  in the `sources` store of the profile's locations database (`<library database>-locations`,
  which also holds connected folders): the browser's file handle (the full path in the desktop
  app), the file's name, and the size, modified time and SHA-256 digest of the version last read or
  written. It lets **Save** write the file and notice changes by other apps. The app writes to the
  disk only on the Save commands and only after you allow it. Nothing about the file is sent.
  **Stop saving to this file** or removing the document deletes the link. Browsers without file
  handles (Firefox, Safari) store none of this.
  Each profile's favourites (`suite-favourites-<profile id>`) and projects
  (`ooxml-suite-projects-<profile id>`) live in localStorage. Favourites are file IDs. A project
  holds its ID, name and a list of local file IDs. Projects do not sync or duplicate the file
  contents. Removing a project leaves its files in the library. A local project bookmark stores
  the project's ID in the URL fragment. The link works in the same workspace on this device.
  It does not grant access to another user or include the project name, file list or search terms.
  Each profile remembers the file layout (`ooxml-suite-file-layout-<profile id>`) and sort
  order (`ooxml-suite-file-sort-<profile id>`) in localStorage. These preferences contain
  only the chosen view and ordering. They never include file names, selections or queries.
  Expanding or collapsing the sidebar beside a document keeps `full` or `rail` for the profile
  (`ooxml-suite-sidebar-<profile id>`).
  The tabs to reopen on the next visit are kept per profile and app in localStorage and, for a
  reload of the same window, in sessionStorage (`ooxml-suite-tabs-<profile id>`, with `-<app>` for
  a standalone app). The entry holds local document IDs, their order, the view that was in front and
  the ID of a document that is still opening. It holds no file names or content. It is on by
  default; **Settings > General > Reopen the documents from last time** turns it off and deletes
  the entry.
  The browser also keeps profiles, theme (`ooxml-suite-theme`), fonts (`ooxml-suite-fonts`),
  Settings (`ooxml-suite-settings`, including the start screen and separate Word and PowerPoint
  thumbnail preferences) and AI preferences in localStorage. AI keys stay in session storage
  only. Settings > Privacy shows how
  much space the app uses and can ask the browser to keep it when space runs low
  (`navigator.storage.persist`); nothing is sent.

## Browser features outside our control

- Text boxes enable the browser's spell checker. Some browsers' enhanced spell checking sends
  text to the browser vendor; that is a browser setting.
- Browser extensions can read any page, including open documents.

## Documentation sites

The documentation sites (`christophervr.github.io/ooxml/...`) bundle their own fonts and search
index and make no third-party requests. Pages that embed a demo apply the sections above.

The release posts (`/ooxml/releases/<version>/`) follow the device's light or dark setting,
except a post designed dark first (2.5 and its migration guide), which opens dark. When
the reader presses the appearance switch, the post stores the chosen mode on this device in
localStorage under `ooxml-suite-theme`, the same key the suite and the documentation hub use, so
the choice carries over between them. Nothing is sent. Clear the key, or choose the mode again in
the suite's Appearance settings, to change it; if the browser blocks storage, the choice lasts
until the page closes.

## Development tooling

Scripts that are not shipped contact external services when a maintainer runs them: the npm
registry, GitHub, Discord announcements, Google Fonts' metadata feed (to refresh the font
catalogue) and a translation API (to draft locale files). None of them run in a reader's
browser.

The DOCX regression corpus downloads missing public fixtures on an explicit maintainer command.
It sends public fixture IDs to `docxcorp.us` and pinned LibreOffice revision and fixture paths to
`raw.githubusercontent.com`. Regenerating the LibreOffice selection requests file listings from
`api.github.com`. The commands keep fixtures and reference PDFs in a maintainer-selected local cache.
For release comparisons, a maintainer seeds a private GitHub repository with those files and the
accepted baseline. GitHub-hosted Windows jobs read the private cache. The workflow publishes
JSON statistics and writes the next accepted baseline to the private repository after a passing run.

### Offline PowerPoint symbol fallback

When Wingdings or Symbol is unavailable, the PowerPoint renderer translates known
characters to Unicode and tries the paragraph font, then a bundled Noto Sans
Symbols 2 subset (U+2000-2BFF). The subset is inline WOFF2 data, enabled without
font downloads. It makes no outbound request, sends no document or font names,
and creates no persistent storage. Image/print exports collect the same font
rule; vector print adds it only when a printed page has symbol-font text. A slide saved as an SVG file embeds it the same way (only when the slide has symbol-font text; `embedSymbolFallback: false` turns it off); it is inline data in the file, never a request. Host CSP must permit `font-src data:` and the viewer's inline styles; the
published pages' and desktop policy (`scripts/checks/csp.mjs`) already does. The font-download setting does not disable
this local fallback. This is approximate symbol substitution, not exact Wingdings
outlines; unmapped symbol bullets use a plain bullet.
