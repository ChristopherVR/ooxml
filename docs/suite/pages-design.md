# GitHub Pages design system

The one visual system for everything served from `https://christophervr.github.io/ooxml/`: the
OOXML Office suite (`site/`, `viewers/office-suite/`), the documentation hub (`site/docs/`) and the
five product documentation sites (`docs/<product>/`). The suite and the docs are different
kinds of page (an application shell and reading pages), so they share tokens, components and rules
rather than one stylesheet.

## Principles

- **Colour comes from the product.** The neutrals are the same everywhere; the only saturated
  colour on a page is its product's accent (or the suite's blue). Product colours never mix on one
  surface except in the app tiles and the start page illustration of their files.
- **Structure is information.** Hairline-joined grids, header bars and tags encode grouping, kind
  and status. Nothing is numbered unless it is a sequence (steps, releases).
- **Text is sentence case.** Labels, buttons, table headers, kickers and tags are set in the UI
  face in sentence case. Monospace is for code, file paths and commands only. No label is set in
  tracked-out capitals, and no arrow glyph is appended to link or button text.
- **Motion is fluid and purposeful.** One easing, four durations, entrances that settle once and
  hover states that lift; see Motion below. `prefers-reduced-motion` turns it all off.
- **Dark first in the app, system in the docs.** The suite opens in dark mode on a first visit
  (light stays one click away in Appearance). The docs and the release posts follow the reader's
  system setting until the reader picks a mode; a post designed dark first (2.5) opens dark instead.

## Tokens

Light and dark share the structure: a canvas, a raised surface, a sunken field, one line colour,
the ink and two softer inks. The values are the suite's own neutrals.

| Token    | Light     | Dark      | Used for                                   |
| -------- | --------- | --------- | ------------------------------------------ |
| canvas   | `#f7f8fa` | `#181a1e` | page and app background                    |
| surface  | `#ffffff` | `#202228` | cards, panels, the sidebar, the editor     |
| sunken   | `#eceef2` | `#121418` | search fields, code backgrounds in the app |
| line     | `#e3e6eb` | `#34383f` | every border and divider (1 px, no shadow) |
| ink      | `#242424` | `#f0f0f0` | text                                       |
| muted    | `#616161` | `#b5b5b5` | secondary text                             |
| faint    | `#8a8a8a` | `#8d8d8d` | placeholders, disabled, decorative strokes |
| ok       | `#16856a` | `#4fc08a` | the storage dot, saved states              |
| danger   | `#c4314b` | `#ff8585` | errors                                     |
| selected | `#e7eef8` | `#29384c` | the active nav item, selected rows (blue)  |

Accents, light then dark. The docs sites use their product's accent for `--vp-c-brand-*` and for
the landing tokens; the suite uses the Office blue and lets the user pick another.

| Product      | Light     | Dark      |
| ------------ | --------- | --------- |
| Office/suite | `#0f6cbd` | `#479ef5` |
| Word         | `#185abd` | `#5b8fe6` |
| Excel        | `#107c41` | `#3fb36b` |
| PowerPoint   | `#c43e1c` | `#e86a40` |
| Visio        | `#3955a3` | `#7b93dc` |
| Teams        | `#6264a7` | `#9a9cf0` |

Radii: 4 px on controls, 8 px on cards, panels and framed grids, 10 px on floating menus, 50% on
avatars. Shadows only on floating layers (menus, dialogs): `0 12px 45px #0003, 0 2px 8px #0001`.

## Type

- **UI and body** use Segoe UI with system fallbacks in both the suite and the product docs.
  Use 13 px in the app chrome and 16 px on reading pages.
- **Display** uses Segoe UI Variable Display at weight 600. Product headings fall back to
  Segoe UI, then the bundled Bricolage Grotesque. Landing titles scale up to 64 px.
- **Code:** `IBM Plex Mono` in the docs, `ui-monospace, 'Cascadia Mono', Consolas` in the suite.
  Code blocks sit on a dark card in both modes.

## Components

**Joined grid.** Tiles share one hairline: `display: grid; gap: 1px; background: line; border: 1px
solid line; border-radius: 8px; overflow: hidden`, each cell `background: surface`. Hover tints the
cell with the accent at 8%. Used for the suite's create tiles, the hub and the app launcher. Product
landing pages separate feature cards with a 1 rem gap.

**Tool card.** One cell of a joined grid that stands for an app, a package or a feature: a 36 px
icon tile top-left (the product colour at 14% as background, at 42% as a 1 px border, the glyph in
the product colour; in the suite the app tiles stay the solid product-colour squares with a white
letter), a 13.5 to 16 px semibold title, one line of muted description, an optional tag beside the
title and a 22 px hairline box with a plus or arrow glyph top-right that takes the accent on hover.

**Section bar.** A section opens with a row: the section title left (display face), a short muted
note right, a hairline below. No kicker above it.

**Tag.** `Alpha`, `Beta`, `Stable`: 10 px semibold, 1 px border in the tone colour at 40%, text
in the tone colour, 3 px radius, 1 px 6 px padding. Tones: alpha amber `#b07a17`, beta blue (the
accent), stable green (`#12715a` light, `ok` dark). A product's tag is the label in
`docs/project/stability.md` and nothing else; a product without a label there carries no tag. Pages do
not announce versions or label things as new: release history lives in the changelogs, reached
through a plain "Releases" link. The one exception is the release post of a coordinated major
(below), which is reached through a "Release notes" link.

**Product strip.** A joined row of the five products under the hub's opening buttons: each cell
is a link to the product's site with its solid 30 px tile, the name, one muted word for what it
makes and its tag in the top-right corner. Cells grow to fill each row, so a narrow window wraps
them without empty cells.

**Hero facts.** The product status, licence and language sit below the guide and demo links.
The copy keeps them in one `kicker` string separated by `·`. The status carries the accent.
The preview has a caption and the same layered icon as its link on the start page.

**Buttons.** Primary: accent background, white text (dark ink on dark-mode accents), 12 px
semibold, 8 px 14 px padding, 4 px radius. Secondary: transparent with a `line-strong` border.
Text link: accent colour, underline on hover.

**Header bar.** 52 px, canvas background, hairline below. Brand left, search centred (sunken field,
`/` focuses it), actions right.

**Docs nav.** Every docs site has the same three entries and nothing else: `Guide` (the site's
getting-started page, or `/guide/` on PowerPoint), `OOXML Office` (the suite, opened in the same
tab) and `Releases`. Everything else (user guide, demos, packages, API, theming, roadmap) lives in
the sidebar. Locales translate the labels but keep the three entries. The appearance switch and
the GitHub link stay visible at 1280 px; nothing falls into the overflow menu.

**Docs sidebar head.** From 960 px, a docs page with a sidebar has no top bar: the head of the
sidebar (`DocsSidebarTop.vue` in each site's theme, mounted through the `sidebar-nav-before` slot)
carries what the bar held, in the hub's order: the product's letter on its accent tile and the
site name, the source link and the appearance switch as 30 px icon buttons, a search field that
opens the site's own search (`/` and Ctrl+K still work), the three nav entries as shortcut rows
and the language select. It stays pinned while the page list scrolls under it. Narrower screens
and the landing page keep the default header, so the phone menu is unchanged. The five themes
hold the same component and the same CSS block; change them together.

**Wide screens.** The sidebar stays at the left edge (272 px, 300 px from 1800 px, 320 px from
2300 px). The article and its outline are one group, centred in what the sidebar leaves: the
article grows from 688 px to 960 px with the window, the outline from 256 px to 288 px, and the
body text steps up to 17 px and 18 px at the same two widths. The hub follows the same rule, so
no docs page leaves half a large monitor empty.

**Languages.** Every docs site has the same five languages (English, French, Spanish, German,
Simplified Chinese) in the language menu (the sidebar head on wide screens, the nav elsewhere).
Each locale translates the landing copy, the nav, the sidebar and the site strings, and every
page a reader works from: getting started, the user-facing guide, architecture, API,
collaboration, framework bindings and the per-framework guides, building blocks, theming,
OneDrive, demos, preservation and releasing. These stay English in every locale, and the locale
sidebar links to the English page: generated lists (Excel's function list, PowerPoint's
customization reference) and the project trackers that change with every parity commit (parity
and roadmap pages, verification, outstanding work, research notes, the ribbon parity and UI
migration logs). On the PowerPoint site, French, Spanish and German cover the guide and the user
guide (`translationScope` in `scripts/checks/check-docs.config.json`); its binding, core and package
reference sections are translated into Chinese only. A translated page keeps the English heading
ids (`## Titre {#english-slug}`) so links into it work from every language, links to the locale's
copy of a page when one exists (`/fr/bindings`), and keeps code blocks identical to English,
comments included. A language-menu link from an untranslated page leads to a missing locale URL,
which the site's one `404.html` (`site/404.html`, served by GitHub Pages for every missing path)
sends to the English page.

**Docs pages move too.** Each docs site mounts `Layout.vue` with `PageMotion.vue`: on every page
change the article and its outline rise 12 px and fade in; sidebar and nav links, pager links and
images answer hover; anchors scroll smoothly. All of it is off under reduced motion.

**Live demo language.** The embedded demo follows the site language: a demo that accepts
`?locale=` (Word, Excel, PowerPoint) is loaded in the locale the reader chose from the nav's
language menu. There is no second language control beside the framework switcher.

**Sidebar.** 228 px, surface background, hairline right. Group captions are 11 px semibold muted
sentence case. The active item has the selected tint, accent text and a 3 px accent bar on the
left. Items that are previews carry a tag.

Beside an open document the suite's sidebar is a 60 px rail: the same icons at the same place, a
hairline for each group caption, the workspace switcher as its emblem and the storage line as a
device icon with its dot. Every item keeps its accessible name and shows it in a tooltip on hover
and keyboard focus. The button at the foot expands it to 228 px, remembered per profile for
documents only. The width changes at once, without a transition, so an editor lays out once. A
phone keeps the drawer and a standalone app has no sidebar.

**Status line.** Home, Chat and Teams end in the suite's 25 px footer. A document does not: its
editor's status bar is the only footer. There the save state is on the document bar at every width
(under the file name on a phone), errors stay in the errors panel, and any other message is a
notice over the foot of the document that leaves by itself. The line stays one live region.

**Assistant.** One way in per place: the title bar's **Assistant** button in a document, in Teams
and in a file collection, the ask box on Home, and the page itself in Chat.

## Motion

The suite and product pages share the following defaults.

- **Easing:** `cubic-bezier(0.22, 1, 0.36, 1)` (a fast start that settles) for everything that
  enters, opens or moves; `cubic-bezier(0.65, 0, 0.35, 1)` only for things that leave.
- **Durations:** 120 ms press, 200 ms hover and toggles, 320 ms open, close, tab change and theme
  cross-fade, 650 ms entrances and reveals.
- **Entrances.** The files on the start page unfold in sequence. Each product preview rises
  once on load and lifts on hover or keyboard focus. Below the fold, each section reveals once as it enters the viewport
  (IntersectionObserver, threshold 0.15): 24 px rise and fade over 650 ms, and the cells of a
  joined grid stagger 60 ms apart. Nothing re-animates when scrolling back up.
- **Hover.** Cards and tiles lift 2 px (`translateY(-2px)`) and take the accent on their border
  or corner box; links underline; primary buttons brighten. Pressing scales to 0.985 for 120 ms.
- **Open and close.** Dialogs, popovers and menus scale from 0.98 and fade over 320 ms; closing
  takes 200 ms. Tabs and the sidebar's active bar move, they do not blink.
- **Theme.** Changing the appearance cross-fades colours over 320 ms.
- Avoid parallax, bounce and blur. The slow outer ring belongs to the workspace and the hub.

The suite implements these rules in `site/styles.css` and `site/workspace-start*.css`.
The product sites share `docs/suite/theme/` and `site/product-icons.css`. Each site supplies
its own `landing.css`, localised copy and section reveals. The hub uses `site/docs/docs.css`
and release posts use `site/releases/releases.css` and `releases.js`.

## The pages

- **Start screen** (`site/`, before the suite loads). A report, slide and workbook unfold beside
  **Open workspace**, **Open file** and **Sample files** on a navy or pale blue canvas. The files respond to
  hover and keyboard focus on the corresponding app links. Visio brings forward a flowchart
  and Teams shows a conversation. System and workspace reduced motion preferences both
  switch previews instantly. On phones the illustration sits below the actions.
  The five app links open the product guides and demos, or standalone apps in a package preview.
  The app launcher reopens the same page as a dialog.
- **Suite home** puts the four blank file types beside each other, with **Open file** and **Create**
  next to the heading. Featured templates give way to recent files as the library fills. The
  permanent **Templates** entry opens all eight designs. The sidebar groups Workspace, Apps and
  Resources. A table and a grid share the same selected files, filters and keyboard actions.
  Search and preview show text from the last saved copy. See the [workspace guide](workspace.md).
- **Document commands in the ribbon layout**: there is no command row. The saved state,
  **Simple view** and the More menu (Save, Rename, Download, Embedded files, Versions, Share in
  Teams) sit at the right end of the tab strip, so the tabs are the only suite
  line above an app's own title bar. On a phone the cluster takes a line of its own.
- **Simple view** (the suite's default for an open document): one 44 px bar on the surface colour, under the
  tabs, replaces each app's ribbon. Left to right: the app tile and file name (the extension
  muted), Save, undo and redo, font family, size, bold, italic, underline and alignment for Word
  and Excel (in an **Aa** popover when space runs out), the slide or page in view in a hairline box,
  then the saved state, **Show ribbon** (the one outlined button), the More menu and focus, which
  also offers the assistant in the More menu while the title bar is away. Icon buttons are 30 px and muted until hovered. Nothing is added inside an editor:
  Word's and Excel's own title bars are hidden through their `title-bar` part while the bar
  stands in for them.
- **The cards look** (`data-office-look="cards"`, set with Simple view and removed with the ribbon
  layout): every region of an editor floats on the workspace colour with 12 px between the cards.
  Panes, canvas and grid have 14 px corners; the ribbon, formula bar, page tabs and menus 12 px.
  Excel's sheet tabs are the foot of the grid's card, and a status bar lies on the workspace with
  no fill or rule. In PowerPoint's Format pane every row has its caption in the first 40% and its
  controls, 32 px high, in the rest. The look changes shape, elevation and density, never a
  colour; forced colours get a 1 px edge for each card, and below 768 px the chrome is flat.
- **Documentation hub** (`site/docs/`): one page in three columns. A 272 px sidebar on the rail
  colour holds the brand, a search field (`/` focuses it; it searches every guide the page links
  to), three shortcuts and every manual grouped under sentence-case captions; the active item has
  the selected tint and the 3 px accent bar. The article opens with a breadcrumb, the title, a
  lead, two buttons and the product strip, then section bars: the three ways in as a joined grid, Simple view with a
  drawn (never screenshotted) app frame, an "I want to / Use" table in a framed panel, and the
  manuals as tool cards. The right column lists the sections and marks the one in view. The
  article and the outline grow with the window up to 1560 px together (1840 px from 2300 px) and
  stay centred in what the sidebar leaves. Under 1180 px the outline goes; under 820 px the
  sidebar becomes a header whose menu button opens the list.
- **Samples gallery** (`site/samples/`, built by `scripts/suite/build-samples-page.mjs` from
  `samples/manifest.json`): the hub's page with its sidebar, search and outline, and one section
  per product. A sample is a hub card in a joined grid with a preview above it: the thumbnail
  bleeds to the card's edges at 16:9 behind a hairline, then the product's solid tile, the title,
  one or two sentences, the features as a plain list under a hairline, the file name and size, and two 30 px
  buttons (the accent "Open in Word", the outlined "Download"). The accent stays the suite's blue;
  the product colours appear only on the tiles. The page ships no script of its own.
- **Product docs landing** uses the shared `ProductHero.vue`. The product preview links to
  the demo. The guide, demo links and product facts sit alongside it on a wide screen and
  above it on a phone. The framework selector uses the product's own install commands.
  Teams shows the client and server commands together. Each site retains its live demo,
  feature cards, guides and support information.
- **Release post** (`/ooxml/releases/<name>/`, from `docs/releases/<name>.md`): the launch
  article of a coordinated major release, linked as "Release notes" from the hub (sidebar, the
  Contributing card and the footer) and from the suite's Resources group. See Release post below.

## Release post

One Markdown file per coordinated major, `docs/releases/<name>.md`, is both the post GitHub
shows and the source of the Pages article. `scripts/release/build-release-notes.mjs` renders it (no
dependencies; `release-markdown.mjs` is the Markdown subset, `release-highlight.mjs` the code
colouring, `release-media.mjs` the pictures) on `site/releases/template.html`, and
`build-suite.mjs` and `build-pages.mjs` call it after copying `site/`, so the page is
`releases/<name>/index.html` with its pictures in `releases/<name>/assets/` and the shared
`releases/releases.css` and `releases.js` beside it. The page is not precached by the PWA (only
the shell and `apps/` are) and needs no `ooxml-root`.

**The Markdown contract.** The renderer handles ATX headings with GitHub's slugs, paragraphs,
nested bullet and numbered lists, bold, italics, inline code, links, images, tables, fenced code,
blockquotes, GitHub alerts (`> [!NOTE]`, `TIP`, `IMPORTANT`, `WARNING`, `CAUTION`), HTML
comments (dropped) and raw HTML blocks (a line that starts with a tag, passed through to the next
blank line). Inline HTML inside a paragraph is escaped, as is every other character. The page
reads these shapes:

- `# Title`, then `**Published:** <date> | **Author:** [name](url)` (the metadata line; the date
  becomes a `<time>`), then an optional image alone in a paragraph (the hero).
- The lede is everything before the first `##`: a paragraph, a list of 4 to 6 pillars whose
  items all start with `**Lead-in:**` (drawn as a joined grid of cards), a fenced install block
  and a `> [!NOTE]` for upgraders. A release folder's optional `showcase.json` can supply a workspace
  tour with install commands and an index of named sections. When a section uses a
  `<div data-showcase="section-id"></div>` marker, the site renders the matching interactive scene.
  Each tab's `notes` names the Markdown headings it displays underneath. Keep benchmark facts in
  the Markdown for GitHub.
- Each `##` is a section (sentence case) in the table of contents, with its `###` features under
  it. A feature is short paragraphs, an optional code block and picture, and a closing
  paragraph that starts with `Learn more`.
- Code: `**file.ts**` alone on the line before a fence names it (otherwise the bar shows the
  language), `_Caption._` alone on the line after the fence captions it. TypeScript and
  JavaScript, JSON, HTML and shell get a light token colouring at build time. A `Before:` or
  `After:` line gives a code sample its labelled red or green header. Adjacent pairs sit side by
  side on wide screens.
- Pictures: `![alt](path)` alone in a paragraph, then an optional `_Caption._` line, then an
  optional stat line `**Before:** 4.8 s · **After:** 0.6 s` (any `**Label:** value` pairs joined
  by `·`; `After` takes the accent). Paths resolve relative to the Markdown file. In a release post, a path not found
  there is looked for in `docs/releases/<name>/`, so write `<name>/assets/clip.gif` (which GitHub
  resolves too). Pictures are copied beside the page with their width and height set. A GIF
  with an MP4 of the same name beside it is a recording: the GIF plays, and under reduced motion
  the MP4 shows instead as a paused `<video controls>` (with `<stem>.poster.webp|png|jpg` as its
  poster when one exists). A still image with an MP4 of the same name shows the paused video with
  controls and uses the image as its poster. A one-pass GIF with a same-name poster and no MP4 starts
  when in view for readers who allow motion. Interactive product previews can loop while visible. Their Enlarge control opens the full-size capture.
- A companion `docs/releases/<name>/migration.md` is published as `/ooxml/releases/<name>/migration.html`.
  Relative links between the release post and its migration guide stay on Pages. Other repository
  links point to the file on GitHub.
- `## Every change, by product` holds one `<a id="changes-<area>"></a>` line followed by a
  `<details>` and `<summary>Name</summary>` and a blank line, then the area's chapter in Markdown
  (`###`/`####` and bullets) and `</details>`. The areas are `changes-core`, `changes-ui-mcp`,
  `changes-word`, `changes-excel`, `changes-powerpoint`, `changes-visio` and
  `changes-openteams`: changelogs link to these anchors, and on Pages a link to one opens the
  list and scrolls to it. Headings inside a list stay out of the table of contents.

**Article.** A 52 px header bar (brand, Docs, Releases, GitHub, the appearance switch). The page
follows `prefers-color-scheme` (`data-appearance-default="system"` on the template's root, read by
`appearance-init.js` before the first paint) until the reader presses the switch, a toggle button
showing the moon in light and the sun in dark; the choice is kept in `ooxml-suite-theme`, shared
with the suite and the hub, and lasts for the page when storage is blocked. A post whose
`showcase.json` says `"appearance": "dark"` is rendered with `data-appearance-default="dark"`
and opens dark when nothing is stored; a stored `light` or `dark` still wins, and a stored
`system` follows the device. Its migration guide does the same. The hero is centred on a
wash of the accent fading into the canvas: the five solid product tiles, the title at up to
96 px with the version in the accent, the metadata line and the hero picture in a hairline
frame. Below, the contents column (220 px, sticky, the current section marked with the
selected tint and the accent bar) sits left of the article; prose is 720 px wide and code,
pictures, the pillars and the change lists 880 px. Under 1180 px the contents fold into a box
above the article.

**Code card.** Dark in both modes: the file name as a tab with an accent underline, the
language and a Copy button (shown by the script; it announces the copy in a live region and
falls back to selecting the code).

**Callout.** The alert tone (note accent, tip `ok`, important Teams violet, warning alpha amber,
caution `danger`) as a 3 px left bar, a 32% border and an 8% tint, with a dot and the label.

**Change list.** One card per area: the area's solid tile (the suite's four-square symbol for the
core, `U` for shared UI and MCP), the name, a muted count of its bullets and a 22 px hairline
box with a chevron that turns. Open all and Close all sit above the first card.

**Motion.** The hero tiles, title, metadata and picture rise on load, staggered; every section,
figure, code card and change list reveals once (its top 15% into the view); the pillar cards
stagger 60 ms apart; an opened list's body rises over 320 ms. All of it is off under reduced
motion, which also swaps recordings for their paused videos.

**Editions.** A post can have a look of its own without a second builder. Its
`docs/releases/<name>/showcase.json` names an `edition`; the page then carries
`data-edition="<edition>"` on `<body>` and loads `site/releases/edition-<edition>.css` (and
`.js` when there is one) after the shared files, and every rule in that stylesheet is scoped to
the attribute, so the other posts cannot pick it up. The post's migration guide wears the same
edition. `scripts/release/release-edition.mjs` adds the markup an edition lays out, and only for a post
that names one:

- each `sections` entry may name a `product` (`word`, `excel`, `powerpoint`, `visio`,
  `teams` or `office`); the hero's index (`edition-index`) becomes one row per product chapter
  with the chapter's `###` features as links, and a last row for the other chapters listed;
- a chapter opens with a `chapter-head` holding its `##` heading and, for a product, links to
  the same features (`chapter-links`). A feature's link is its heading without the chapter's
  name in front, so `### Word Draw` under `## Word` is the link "Draw" and keeps a unique anchor;
- each `###` feature is wrapped: its heading, then its text and recordings in the order the
  Markdown gives them, then its limits (a paragraph that starts with `**Not yet:**`) and its
  `Learn more` link.

OOXML 2.5 wears the `letter` edition: a stark page on black that reads like a letter, with
motion as its character. It is the one page that leaves the suite's palette, on purpose, and it
does so only inside `[data-edition='letter']`.

- **Dark first.** The post sets `"appearance": "dark"`. Dark is black (`#000`), off-white text
  (`#ededed`, 18:1) and one grey for everything secondary (`#8f8f94`, 6.6:1); hairlines are
  `#1c1c1f` and `#2b2b2f`. Light is the same page on `#fcfcfb` with `#111113` and `#5c5c62`. The
  appearance switch is the words "Dark mode on" or "Dark mode off" in small monospace in the
  header, not an icon.
- **One column.** 720 px, centred, text set left, 120 to 240 px between chapters. No cards,
  tiles, badges, gradients or shadows, and no pictures but the recordings.
- **Type.** One sans for everything read; monospace, small and in sentence case, for labels: the
  date and author, "Not yet:", the recording controls, counts, file names and code. Inline code
  has no background. Links keep a faint 1 px underline that turns solid on hover and focus, so
  they never depend on colour.
- **Hero.** The title ("OOXML 2.5", up to 112 px at weight 600), the date and author in
  monospace, one sentence. Under a hairline, the contents: a line per product (an 8 px dot in
  its colour, its name, its features) and one for the other chapters.
- **Chapters and entries.** A chapter is white space, a hairline, then its name (up to 68 px)
  with its product's dot and links to its features. An entry is its name, a few sentences, the
  recording across the column in a 1 px frame with a 6 px radius, a caption in small grey
  (`_Caption._` under the picture in the Markdown) beside the Pause recording and Full size
  controls, then "Not yet" and Learn more in grey.
- **A product's colour** is only ever its dot (lifted in dark so it reads on black): Word blue,
  Excel green, PowerPoint orange, Visio, Teams violet, the suite's blue.
- **Code and lists.** Code is a dark block with no border and no language badge; before and
  after keep their colour on the label only and stack. A table has rules and no box. The change
  lists are rows between hairlines with a monospace count and a plus that turns to a minus.

**Motion in the letter edition.** `edition-letter.js` marks what moves and adds `motion` to the
body last, so without the script, or with reduced motion, the page is simply all there. Only
opacity, transform, translate and scale change; nothing is hidden from the accessibility tree
or from find-in-page.

- On load, from the stylesheet alone (so nothing shows first and then hides): the title rises,
  its number after it, then the date, the sentence, the hairline drawing across and the
  contents line by line, each dot popping in.
- On scroll, once each, by IntersectionObserver: headings come up word by word from behind
  their baseline (the heading keeps its full text as its accessible name), paragraphs, list
  items and code rise 32 px, a recording grows into its frame from 0.92 while the picture
  settles from 1.14, a chapter's hairline draws across and its dot pops with a spring.
- Tied to the scroll position where the browser supports `animation-timeline`: the hero stays
  put and recedes while the page slides over it (wide and tall windows only), each recording
  drifts 36 px against the text, and a 2 px line across the top of the window draws with the
  reader's progress. Other browsers get the reveals without these.
- What is already on screen when the script runs (a link into the page, a reload half way
  down) is left as it is; a part above the window, a part that takes focus and the part a link
  lands on are shown at once.

## Do not

- Do not introduce a second palette, a paper tint, a scanline or a grain texture.
- Do not set labels in monospace capitals, add kickers above headings, or append arrows to text.
- Do not add drop shadows to cards or screenshots; frame them with the line colour.
- Do not name the external sites this direction was compared against, in code, docs or commits.
