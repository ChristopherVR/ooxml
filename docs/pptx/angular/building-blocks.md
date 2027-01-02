---
title: Building Blocks
description: Compose your own PowerPoint shell in Angular from the canvas, a compact toolbar and the slide thumbnail rail, and finish picker and dialog workflows with your own UI through the shared building-block actions.
---

# Building Blocks

`ViewerBuildingBlocks` is the Angular counterpart of React's
[`useViewerBuildingBlocks`](/react/hooks#public-hooks) and vanilla's
[`createViewerBuildingBlocks`](/vanilla/building-blocks). It runs the viewer's own editor services
behind standalone components and lets you place them yourself:

| Block           | Component                      | Notes                                                                   |
| --------------- | ------------------------------ | ----------------------------------------------------------------------- |
| Slide canvas    | `pptx-building-blocks-canvas`  | The deck loads with the blocks. Selection, inline text, gestures, undo. |
| Compact toolbar | `pptx-building-blocks-toolbar` | History, insert, editing, view and navigation controls (`[include]`).   |
| Slides pane     | `pptx-slides-pane`             | The thumbnail rail; selecting a thumbnail shows that slide.             |
| Slide show      | `pptx-building-blocks-show`    | Optional: the full-screen show with its pen and the question about ink. |

Each takes the blocks through `[blocks]`. The canvas is not named `pptx-slide-canvas` because the
public `SlideCanvasComponent` already owns that tag.

```ts
import {
	BuildingBlocksCanvasComponent,
	BuildingBlocksSlidesPaneComponent,
	BuildingBlocksToolbarComponent,
	createViewerBuildingBlocks,
	VIEWER_BUILDING_BLOCKS_PROVIDERS,
} from 'pptx-angular-viewer';

@Component({
	selector: 'my-shell',
	standalone: true,
	// One composition per host component: the editor services are scoped to it.
	providers: [...VIEWER_BUILDING_BLOCKS_PROVIDERS],
	imports: [
		BuildingBlocksToolbarComponent,
		BuildingBlocksSlidesPaneComponent,
		BuildingBlocksCanvasComponent,
	],
	template: `
		<pptx-building-blocks-toolbar [blocks]="blocks" />
		<pptx-slides-pane [blocks]="blocks" />
		<pptx-building-blocks-canvas [blocks]="blocks" />
	`,
})
export class MyShell {
	readonly content = signal<Uint8Array | null>(null);
	readonly blocks = createViewerBuildingBlocks(() => ({
		content: this.content(),
		canEdit: true,
		onRequest: (request) => this.openMyPicker(request),
		onDirtyChange: (dirty) => (this.saveDisabled = !dirty),
	}));
}
```

`createViewerBuildingBlocks(() => options)` must run in an injection context (a field initialiser
or constructor); it keeps the options in step with the signals the function reads. `blocks.update(options)`
does the same by hand. The blocks are view-only until `canEdit: true`, as in every binding.

`content`, `canEdit`, every callback, `onRequest`, `fileLimits`, `hiddenActions`,
`listConversionScope`, `fonts`, `googleFonts`, `allowExternalContent` (both also lock their Trust Center
settings) and `collaboration` apply at once, without remounting the canvas; `limits` and
`initialSlide` apply to the next load. Changing `content` to a different file reloads the deck.
A deck's linked pictures and media stay withheld until the user chooses Enable Content on the
security bar you render (see [Linked pictures and media](#linked-pictures-and-media)), or
`allowExternalContent: true` or the Trust Center option allows them.

## State and actions

Both are signals:

- `blocks.state()` is
  `{ mode, loading, error, slideIndex, slideCount, canUndo, canRedo, dirty, shellState, collaborationState }`
  (`mode` reads `preview` until editing is granted); `blocks.mode()`, `blocks.loading()`,
  `blocks.error()`, `blocks.shellState()` and `blocks.collaborationState()` are computed from it.
- `blocks.actions()` is the shared `ViewerBuildingBlockActions` (a new object whenever anything it
  reports changes), identical in shape to every other binding's.

## Collaboration and shell state

`collaboration` takes the same configuration as the full viewer, including a
[host-owned Yjs session](/guide/host-owned-collaboration) (`externalSession`). Setting it joins the
room, a new configuration object rejoins, and clearing it leaves; the open deck, its edits and the
canvas stay. Remote cursors and selections draw on the canvas. `blocks.state()` also carries the shell:

- `shellState`: `{ canEdit, status, failure, remoteUsers, connectedCount }`, the effective edit permission
  (your `canEdit` is a ceiling; a `viewer` role or a room that has not synced yet takes it away, and
  `mode` reads `preview` then) and the connection. Pass it to `describeCollaborationShellState` for a
  localised status line; `failure` names why a session in the `error` status could not start
  (`collaborationFailureMessageKey` maps it to a translation key).
- `collaborationState`: the shared `CollaborationState` (`active`, `roomId`, `status`, `synced`,
  `people`), `status: 'off'` while not sharing; the value the full viewer's collaboration-change
  event reports.

## Linked pictures and media

As in Microsoft PowerPoint, a deck that links pictures or media to the web opens without
downloading them. The deck keeps the links: saving writes them back, and collaborators receive
them. The canvas does not draw PowerPoint's security bar: `blocks.externalContent()` (a signal of
`{ barVisible, allowed, enable, close }`) says when to show it. Render the exported
`ExternalContentBarComponent` (`pptx-external-content-bar`, or your own) and wire its `(enable)`
output to `enable()` and `(closeBar)` to `close()`.

Enable Content redraws the canvas and the slides pane with the linked content, for this viewer
only. Nothing reloads: the slide on screen, unsaved edits, the dirty state, undo history, autosave
and a collaboration session carry on, and each collaborator decides for themselves. `allowed` says
whether the blocks draw the linked content now; a host that draws slides itself passes it on, for
example to `pptx-slide-thumbnail` as `[linkedContent]`. Close keeps the content withheld, and the
next presentation asks again. The `allowExternalContent` option (`true` or `false`) answers for the
user, and then the bar never shows.

```html
@if (blocks.externalContent().barVisible) {
<pptx-external-content-bar
	(enable)="blocks.externalContent().enable()"
	(closeBar)="blocks.externalContent().close()"
/>
}
<!-- A host's own thumbnails redraw on Enable Content too. -->
<pptx-slide-thumbnail
	[slide]="slide"
	[canvasSize]="blocks.shell.loader.canvasSize()"
	[linkedContent]="blocks.externalContent().allowed"
/>
```

## Host-owned workflows

The blocks mount no file inputs and no dialogs. A toolbar control or a canvas gesture that needs one
raises a request instead: `onRequest(request)` is called and `blocks.actions().pending` holds it until
you finish it with the matching operation or call `actions().cancel()`.

| Request                              | Raised by                                  | Finish with                                |
| ------------------------------------ | ------------------------------------------ | ------------------------------------------ |
| `{ kind: 'image' }`                  | Pictures                                   | `actions().insertImage(file)`              |
| `{ kind: 'media' }`                  | Media                                      | `actions().insertMedia(file)`              |
| `{ kind: 'chart' }`                  | Chart                                      | `actions().chart.insert(kind, options)`    |
| `{ kind: 'smartArt' }`               | SmartArt                                   | `actions().smartArt.insert(layout, items)` |
| `{ kind: 'equation', existingOmml }` | Equation, or double-clicking an equation   | `actions().equation.insert / update`       |
| `{ kind: 'hyperlink' }`              | Link, Ctrl+K                               | `actions().hyperlink.apply / remove`       |
| `{ kind: 'shortcuts', open }`        | `?`, Ctrl+/, `actions().shortcuts.setOpen` | render `actions().shortcuts.catalogue`     |

Ctrl+F and Ctrl+H on the canvas open your find bar (`actions().findReplace.open`); render it from
`actions().findReplace`. The canvas marks the matched text itself, as the full viewer and React do: each match is a `<mark data-pptx-find-match>` (`current` for the current match, `match` for the others) inside the run, decided by the shared `findTextHighlightsByElement` / `highlightFindMatches`. Keyboard shortcuts act while focus is in the canvas or on the page
body.

The file and slide show dialogs are groups on `actions()` too: `passwordProtection`,
`documentProperties`, `fontEmbedding`, `digitalSignatures`, `setUpSlideShow`, `customShows`,
`broadcast` (reports that it is not supported) and `shortcuts`. Layout apply and Reset are
`actions().layout.apply(path)` and `actions().layout.reset()`. Every operation returns
`{ ok: true }` or `{ ok: false, code }`; `actions().availability` says which can run now and why not.
See [React's building blocks](/react/hooks#picker-dialog-and-layout-workflows-from-your-own-controls)
for each operation.

## Toolbar groups and hidden controls

`<pptx-building-blocks-toolbar [include]="['history', 'insert']" />` renders only those groups.
`hiddenActions` removes controls as in the full viewer: `undo`, `redo`, `insert`, `zoom` and
`navigation`. Controls are plain `<button data-control="...">` elements inside
`<span data-group="...">`.

## Element render errors

A slide element whose renderer throws is left out on its own: its neighbours, the slide and the
viewer stay, on the canvas, the thumbnails, the slide show, the reading view and the previews.
The document is not changed. Pass `onElementRenderError` (in the `createViewerBuildingBlocks` options; it reaches the canvas and slides pane blocks) to hear about it; the full
viewer takes the same option. It receives the error and an `ElementRenderErrorContext`
(`elementId`, `elementType` and, where the surface knows it, `slideId`; both types are exported).
Without it the viewer calls `console.error(error, context)`, which is also the fallback when the
callback throws, so a failing reporter never takes the viewer down.

Angular has no error boundaries, so each element is rendered through `*pptxElementBoundary`, which creates and checks the element view inside a try/catch whenever the slide is checked. Replacing the failed element object (even with the same id) or changing its id renders
it again; re-rendering the same failed object does not retry. Not caught: event handler errors (as in React), and an error thrown when Angular refreshes only that element because a signal inside it changed; those reach your `ErrorHandler`.

## Slide show

Place `<pptx-building-blocks-show [blocks]="blocks" />` (`BuildingBlocksShowComponent`) anywhere in
your shell to get a slide show. It draws nothing until a show runs. `blocks.startShow('beginning')`
and `blocks.startShow('current')` start one, and so do F5 and Shift+F5 and
`actions().customShows.start(id)`; `blocks.mode()` reads `present` while it runs. Without that block
`startShow` returns `false`, F5 and Shift+F5 stay with your page, and `customShows.start` only
selects the show and shows its first slide.

The show has its toolbar with the pen, the highlighter, the eraser and the laser pointer, as in the
full viewer. When a show ends with ink on its slides, the block asks whether to keep it. Escape and
the close button keep the ink, as one edit that Undo takes back; only Discard drops it. The
**Prompt to keep ink annotations** option turns the question off, and the ink is then dropped. A read-only
deck cannot keep ink, so its show ends without the question and without the ink.
Presenter View is not part of the block.

## Not included

The blocks render no panes, ribbon, status bar or notes, and no dialog but the question above.
Broadcast cannot be run from the building blocks
(`actions().unmountedDialogActions`). Hosts that need the bundled chrome should use
`<pptx-viewer>`.
