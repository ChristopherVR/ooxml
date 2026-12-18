---
title: Runtime Environments
description: Where pptx-viewer runs (browser, Node.js, Web Worker) and platform-specific behaviour that follows from running inside a browser sandbox.
---

# Runtime environments

`pptx-viewer` splits into a DOM-free core engine and browser-only UI bindings. This page covers where each part runs, and behaviour that follows directly from the browser sandbox rather than from a missing feature.

## Where it runs

| Environment              | Works     | Caveats                                                                                                                                                                              |
| ------------------------ | --------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Browser                  | Yes       | The full feature set: parsing, rendering, editing, export, collaboration.                                                                                                            |
| Node.js (and serverless) | Core only | `pptx-viewer-core` (load, edit, save, Markdown/SVG conversion, encryption) is DOM-free. The UI bindings, raster export (`html2canvas`), and EMF/WMF conversion are browser features. |
| Web Worker               | Core only | Same scope as Node.js: the engine has no DOM dependency.                                                                                                                             |

## Platform notes

These are not gaps to be closed: they follow directly from running inside a browser's security sandbox, which cannot do what the desktop application can.

### Fonts

A browser has no font catalogue of its own to draw on the way the desktop app does, so `pptx-viewer` resolves each deck font in three steps: use it as-is when the reader's machine has it installed, otherwise fetch its verified metric-compatible clone from Google Fonts before layout (Calibri -> Carlito, Cambria -> Caladea, Arial -> Arimo, Times New Roman -> Tinos, Courier New -> Cousine, Georgia -> Gelasio, so line breaks and text extents still match PowerPoint), and only when neither exists fall back through PANOSE classification to a same-class generic font, which can shift metrics.

While a deck loads, the viewer waits briefly (150 ms) for the Google Fonts faces its slides draw, so cached faces never appear in a stand-in first. A first download on a slow network does not hold the deck back: after 150 ms, or at once when the request fails (offline, blocked), the deck is shown with metric-compatible substitutes, the status bar reads "Downloading fonts (1 of 2)" while the download runs, and a late face is laid out again when it arrives. Installed and embedded fonts need no wait.

The Home font dropdown in all five bindings also lists supported Google Fonts weights,
for example `DM Sans Light`, `DM Sans Medium` and `DM Sans SemiBold`. Regular keeps the
plain family name; choosing a weight preserves that name on save. The bundled metadata
does not invent faces for unknown, embedded or custom fonts. Hosts can opt into the same
`{ family, weight }` variants with `buildFontCatalog({ includeWeightVariants: true })` from
`ooxml-ui/pptx/render/font-catalog`, without importing the editor. The default catalogue
output is unchanged. See the [font-picker API table](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/font-loading.md#font-picker-weights).

A host that licenses a deck's fonts can hand the files to the viewer with the `fonts` option, on every binding: URL sources (`blob:`, base64 `data:` or `http(s):`), font bytes (`{ family, data: Uint8Array, bold?, italic? }`) or `FontFace` objects. They are registered in the page's font set before a loaded deck is shown, so its first layout already uses them, and a family they supply counts as installed, so no Google Fonts request is made for it. They are listed first in the Home font picker and are used by WordArt outlines, slide image exports and printing as well as on screen; the PDF export embeds the bytes and the `data:` and `blob:` sources. Changing the option registers the new faces, removes the old ones (WordArt outlines included) and measures the text again; unmounting the viewer removes them all. Nothing is stored, and nothing is fetched except an `http(s):` source the host names.

### Fonts and privacy {#fonts-and-privacy}

Fetching a clone from Google Fonts means the reader's browser contacts `fonts.googleapis.com` and `fonts.gstatic.com`, which reveals the reader's IP address to Google. By default the reader decides with the File > Options > Trust Center option "Download fonts that are not installed or embedded (Google Fonts)", which is on. Turning it off applies at once to the open deck (the viewer removes its webfont stylesheet) and to every later load, and the choice is saved with the other options. A host can decide instead with the `googleFonts` option, available on every binding:

- unset (the default): the Trust Center option decides; when it is on, clones are loaded from Google Fonts as described above;
- `googleFonts: false`: no request goes to Google; text uses installed fonts, fonts embedded in the deck, or the PANOSE fallback, so line breaks can differ from PowerPoint. The Trust Center option is shown off and read-only;
- `googleFonts: { baseUrl: 'https://fonts.example.com/css2' }`: the same CSS2 request goes to a self-hosted mirror instead, and the Trust Center option is shown on and read-only. The mirror must answer the Google Fonts CSS2 query format (`?family=...&display=swap`) with compatible `@font-face` CSS, and its font files should be self-hosted too so no request reaches Google. A `baseUrl` that is not an absolute `http(s)` URL turns the fallback off (the option is then shown off and read-only) and logs a warning.

The option also governs the WordArt glyph-outline fetch and the webfonts inlined into slide image exports, since both reuse the stylesheet URL the viewer resolved. Both read the CSS and font files with `fetch()`, so a mirror must send CORS headers (`Access-Control-Allow-Origin`) for them to work, as Google's own servers do.

How the viewer picks a face for each run, and how it waits for downloads, is described in [font loading](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/font-loading.md). Every request the packages can make is listed in [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md).

### External content and privacy {#external-content-and-privacy}

A deck can link pictures (including picture fills and picture bullets), videos, audio, poster frames and the sounds that play with animations, transitions and hyperlinks to other servers (`TargetMode="External"` relationships) instead of embedding them. Fetching them tells whoever runs that server the reader's IP address and that the deck was opened. As in Microsoft PowerPoint, the viewer fetches none of them when a deck opens: a security bar under the ribbon says "References to external pictures and other media have been blocked" and offers **Enable Content**, which then draws them. Nothing reopens: edits, saved or not, the slide on screen and undo history are kept. The choice lasts until another presentation is opened and is not stored. [PowerPoint's own default](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/external-content.md) records the sources. The Trust Center option "Allow external content" (off by default) fetches without asking. A host can decide instead with the `allowExternalContent` option, available on every binding:

- unset (the default): blocked, with the security bar, unless the reader turned the Trust Center option on;
- `allowExternalContent: false`: no linked content is fetched and no bar is shown, so slides show embedded content only, and the Trust Center option is shown off and read-only;
- `allowExternalContent: true`: linked content is fetched without asking (like PowerPoint's "Unblock automatic download of linked images" policy), and the option is shown on and read-only.

The value applies to every deck the viewer opens, including decks opened for Compare and slides reused from another file; a change applies at once, without reloading the deck. Hyperlinks are not affected: they open only when the reader follows them. Fonts are separate: deck fonts that are neither installed nor embedded load from Google Fonts unless the Trust Center option "Download fonts that are not installed or embedded" or the `googleFonts` option turns that off (see [Fonts and privacy](#fonts-and-privacy)).

In a collaboration session the linked addresses are part of the shared deck, but each participant's viewer decides for itself what to fetch: every participant sees the security bar and chooses Enable Content on their own, and one participant's choice never makes another's browser contact the linked server. `allowExternalContent` applies to each viewer in the same way.

### Load limits {#load-limits}

A host that opens decks it does not trust (uploads from the public, attachments) can bound the work one deck may cause with the `limits` option, available on every binding and passed straight to `PptxHandler.load`:

| Field                  | Default  | Bounds                                                                                         |
| ---------------------- | -------- | ---------------------------------------------------------------------------------------------- |
| `maxInputBytes`        | no limit | The file as given to the viewer, checked before it is opened.                                  |
| `maxUncompressedBytes` | 500 MiB  | The archive once inflated, checked from the declared sizes and again while each part is read.  |
| `maxEntries`           | 65,536   | The parts (ZIP entries) in the archive; 65,536 is also the highest value accepted.             |
| `maxSlides`            | no limit | The slides listed in `ppt/presentation.xml`, checked before any slide is parsed.               |
| `maxShapes`            | no limit | The elements authored on the slides (group members included), counted as each slide is parsed. |

Unset, or a field left out, keeps the default, so a viewer without `limits` behaves as before. A deck over a limit stops loading at that check and the viewer shows its load-error screen with a localized message that names the limit and the deck's value, for example "This presentation has 120 slides, more than the 100 this viewer accepts." A value that is not a positive finite number is rejected as an error rather than ignored. The limits apply to the deck the viewer opens (the `content` / `source` deck and File > Open), not to a file the user picks for Compare or Reuse Slides; a change applies from the next load. Without the viewer, pass the same object as `handler.load(buffer, { limits })` (see [Load options](../core/loading.md#load-options)).

### Sandboxed frames and the audience window {#sandboxed-audience-window}

A host that shows untrusted decks can put the viewer in an `<iframe sandbox="allow-scripts allow-popups">` without `allow-same-origin`. The frame then has an opaque origin: it has no IndexedDB and no `BroadcastChannel` partner, and its address may be `about:srcdoc` or a `blob:` URL. Presenter View's Open Audience Window uses all three by default (it stores the deck in IndexedDB, keeps the audience in step over a `BroadcastChannel` and opens the audience window on the page's own address), so in such a frame it cannot work on its own. When the hand-off fails, the viewer closes the blank audience window and reports it through its error callback (`onError`, `@error`, `(error)`, `onerror`) with "The audience window could not receive the presentation, so it was closed."; it never fails silently.

The `presenterSession` option, available on every binding (React, Vue, Angular, Svelte and vanilla), lets the host carry the hand-off itself. Each hook it leaves out keeps its default.

| Hook                                   | Side      | Replaces                                                                                                                                                                                                                                      |
| -------------------------------------- | --------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `audienceUrl(sessionId)`               | presenter | The page the audience window opens (this page's address). Must be HTTP(S) without credentials; the viewer appends `#pptx-audience&nonce=<sessionId>`.                                                                                         |
| `storeDeck(sessionId, bytes, context)` | presenter | The IndexedDB store. `context.audienceWindow` is the `Window` `window.open()` returned, still blank: answer the audience page's request once it has loaded rather than posting the deck now.                                                  |
| `loadDeck(sessionId)`                  | audience  | Reading the deck back. An audience viewer given no deck of its own calls it once on mount (the vanilla viewer also reads the IndexedDB copy without the hook; the framework bindings leave the default audience load to the host, as before). |
| `channel`                              | both      | The `BroadcastChannel` for snapshots (slide, pointer, blackout, ink, captions). The host owns it: the viewer subscribes and unsubscribes but never closes it. `createChannel()` instead opens one per session, which the viewer closes.       |
| `clearDeck(sessionId)`                 | both      | Dropping the stored deck when the session ends. Make it idempotent.                                                                                                                                                                           |

Pass the same option to the presenter's viewer and to the audience page's viewer. In React, Vue, Angular and Svelte the option is read when the viewer (Vue: the slide show) mounts; the Angular audience connects after its first render, once its inputs are set.

**Treat the hand-off as a private data transfer.** It includes the whole deck and speaker
notes. Snapshots can also carry captions and ink. The viewer does not choose a network
transport; the host is responsible for verifying the recipient before sharing any of this
data. The session ID correlates messages; it does not authenticate a recipient.

- **When using `window.postMessage` with a non-opaque recipient:** configure the expected
  origin, including its scheme, host and port. Use that exact `targetOrigin` when sending
  private data. When receiving, verify the sender's expected `event.origin` and
  `event.source`, then check the session ID and message shape before accepting it.
  A window reference identifies the window, not the document currently loaded there.
  See [MDN's guidance for sending window messages](https://developer.mozilla.org/en-US/docs/Web/API/Window/postMessage#security_concerns).
- **When a participant is opaque:** the string `"null"` does not identify a trusted origin.
  Do not pass deck bytes or snapshots in wildcard window messages. Have the trusted host
  establish a private, verified channel for the two participants before transferring data,
  for example by supplying a per-session port through an existing authenticated host bridge.
  If the host cannot verify the hand-off, refuse it instead of retrying with a wildcard.

Wire the host's verified transport into the viewer on both sides:

```ts
// Host-provided PptxPresenterSessionOptions for the presenter and audience roles.
createPptxViewer(frameRoot, { source, presenterSession: presenterOptions });
createPptxViewer(audienceRoot, { presenterSession: audienceOptions });
```

The demos' `?hostAudience=1` mode (`demos/pptx/shared/demo-presenter-session.ts`) shows the
non-opaque case only: both windows are the demo's own page, so it posts every message to that
page's origin and accepts one only from the expected window at that origin. It is not a pattern
for an opaque frame.

The frame still needs `allow-popups` to open an audience window. The option does not change
any sandbox flags; the popup may inherit the frame's restrictions and have an opaque origin
even when its address is HTTP(S). Do not relax the sandbox solely to make this feature work.
Discard the stored deck and tear down host-owned listeners or ports when a session ends
or the verified hand-off fails. See [Privacy](../../../PRIVACY.md) for what the viewer shares.

### What the audience window shows {#audience-window-chrome}

The audience window only mirrors the presenter, as in PowerPoint. In every binding it shows the
slides and what the presenter shares with it (laser, ink, blank screen, captions), and nothing that takes input: no
slide-show toolbar, no touch controls, no right-click menu, and a click or swipe on the slide does
nothing (keys were already ignored). When the presenter ends the show and the browser refuses to
close the window, the black end screen reads "End of slide show." without "click to exit". The
shared `slideShowChrome()` in `ooxml-ui/pptx` makes this decision for every binding.

The presenter draws with the pen, highlighter, eraser and laser of the Presenter View toolbar on
the console's current slide, in every binding. On a phone (a viewport narrower than 768px, or a
touch screen under 500px tall and narrower than 1024px, which is a phone turned sideways) every binding shows a
single-column console in place of the split-screen one, and the same four tools sit above the
current slide and draw on it the same way. That console fits the current slide to the screen with
the deck's aspect ratio: across the width when the phone is upright, and on the left beside the
notes, within the height too, when it is turned sideways (the shared `mobilePresenterLayout()`).
Below the slide come the next slide, the speaker notes and Previous and Next. Turning the phone or
resizing the window across that width swaps the console while the show runs. The split-screen
console fits its slide to its pane in every binding and refits it when the pane changes size.
The audience window draws that ink and the laser dot
over the slide itself, not over the whole window: when the window's shape differs from the slide's
and the slide is letterboxed, the dot and the strokes stay on the content the presenter marked. The
blank screen and the captions still cover the whole window. The shared `presenterInkMirror()` and
`createPresenterInkInput()` in `ooxml-ui/pptx` decide the geometry and the input for every binding.

To style the audience window, target the `pptx-audience` class or the `data-pptx-audience`
attribute. The vanilla viewer, React and Svelte set both on the viewer root, Vue and Angular on the
slide-show overlay (Vue teleports it to `<body>`); vanilla also sets `pptxv-audience`.

```css
[data-pptx-audience] {
	cursor: none;
}
```

### Run program actions (`ppaction://program`)

PowerPoint's "Run program" action setting is parsed and round-tripped losslessly (the authored program path/command survives load and save unchanged), and the Action Settings dialog lets you view and edit it like any other action while editing. What a browser cannot do is what PowerPoint itself does when the action fires during a show: launch a local executable. No web platform API exists for that, by design (a page that could launch arbitrary local programs would be a critical security hole).

Instead, clicking a Run-Program shape during a running show shows a non-blocking notice naming the exact resolved command (the path and whatever arguments the author typed - OOXML stores them as one opaque string, there is nothing to split) with a one-click Copy button, so the presenter can see what PowerPoint would have run and launch it themselves outside the browser if they choose. The click still counts as handled (the show does not also advance), matching every other action type. Implemented once as a shared decision function (`src/ui/src/pptx/render/presentation-action.ts`'s `runProgram` intent, plus `src/ui/src/pptx/render/run-program-notice.ts`), consumed identically by all five bindings, with `e2e/pptx/run-program-notice.spec.ts` exercising the notice, the Copy button, and click-consumption against all five demos.

Two real bugs surfaced and were fixed while building this: React initially rendered the notice as a sibling of the element the running show calls `requestFullscreen()` on, and a real OS-level fullscreen element's top layer paints above everything outside it regardless of CSS `z-index`, so the Copy button was visible but not clickable; it now renders through the show stage's own overlay slot, alongside the other show-only chrome. Separately, a target string that is not URI-shaped (a typed path like `notepad.exe C:\temp\notes.txt`) was not being recognised as an external relationship target on save, so the written package failed `TargetMode="External"` validation for `ppaction://program`, `hlinkfile`, and `hlinkpres` alike; the save path now forces `External` for all three.

### Media playback

Audio and video playback depends on the browser's own codec support: WMV and other legacy codecs may not play, and DRM-protected media will not play. This is a platform fact, not a missing feature: `pptx-viewer` hands playback to the browser's native media element, and a browser only decodes what it ships a codec for.

## Related reading

- [Limitations](/guide/limitations) - open, unresolved gaps.
- [Visual Effect Fidelity](/guide/visual-effects) - CSS/SVG effect approximations and the evidence behind them.
