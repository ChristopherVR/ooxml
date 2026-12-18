# Collaboration, defaults and the assistant

Every framework package gives your application three helpers beside the editor:

- **Collaboration hooks** report who is in the room and let your own Share button join or leave it.
- **A defaults provider** sets theme, colours and language for every editor below it.
- **An assistant bridge** serves the workbook tools to a model you bring, and holds each edit until a person approves it.

The helpers work through the editor element. The package ships no chat panel, includes no model
provider and makes no network request for the assistant. Sharing talks only to the server you
give it, as on the [collaboration](/collaboration) page.

## Collaboration hooks

Each framework has one call for the editor you mount. It returns the room state and three
commands: `join(options)`, `leave()` and `reconnect()`.

| Framework | Call                                                                    |
| --------- | ----------------------------------------------------------------------- |
| React     | `useExcelCollaboration(ref)`                                            |
| Vue       | `useExcelCollaboration(editor)`, with `editor` a template ref           |
| Solid     | `createExcelCollaboration(handle)`, with `handle` the `editorRef` value |
| Angular   | `injectExcelCollaboration(editor)`, with `editor` a `viewChild` signal  |
| Svelte    | `useExcelCollaboration(() => editor?.element)` from `/runtime`          |
| Vanilla   | `createExcelCollaboration()`, then `follow(editor)`                     |

The state has these fields:

- `active`, `roomId`, `status` and `synced`: the room, as the editor reports it. `active` is false
  when the editor is not shared.
- `people`: everybody in the room, this window first. `peers` leaves this window out.
- `owner`: who holds the room: `prop` (the `collaboration` prop), `join` (your call), `editor`
  (the user, from the Share dialog) or `none`.
- `mounted` and `joining`: whether the editor is on the page, and whether a `join` is waiting.
- `error`: why the last join failed, or why sharing stopped. A failed `join` also rejects.

The commands:

- `join(options)` shares the document in a room. Its promise resolves once the room is open. It
  may be called before the editor is mounted: it waits for the editor.
- `leave()` ends a room that `join` opened, or one the person started from the Share dialog (owner `editor`). It returns false when there is no such room or when the `collaboration` prop holds it.
- `reconnect()` restarts the connection and keeps the document. It returns false when the
  editor is not shared.

The rules:

- **The `collaboration` prop wins.** While the prop holds a room, `join` is refused and the
  prop is left alone. A prop set after a `join` takes the room over. Clearing the prop does not
  bring the joined room back.
- **A remounted editor joins again.** Remounting does not end the join.
- **The building blocks' handle works too.** Pass the handle (`handle: ref` in the options of `useViewerBuildingBlocks`) and the hooks follow its canvas through mount, unmount and remount.
- **Unmounting the component that calls the hook does not leave the room.** Closing a side panel
  does not stop sharing. Unmounting the editor does.
- **`join` takes the same options as the `collaboration` prop**, such as `roomId`, `serverUrl`
  and `user`. Without `serverUrl`, sharing works only between windows of the same browser.

React:

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelCollaboration,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const sharing = useExcelCollaboration(editor);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.active ? 'Shared' : 'Share'}
			</button>
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
```

Vue:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelCollaboration, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">
		{{ sharing.state.value.active ? 'Shared' : 'Share' }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid:

```tsx
import { createSignal } from 'solid-js';
import { createExcelCollaboration, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const sharing = createExcelCollaboration(handle);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.state().active ? 'Shared' : 'Share'}
			</button>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular:

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'budget-2026' })">
			{{ sharing.state().active ? 'Shared' : 'Share' }}
		</button>
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor);
}
```

Svelte:

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element);
</script>

<button onclick={() => sharing.join({ roomId: 'budget-2026' })}>
	{sharing.state.active ? 'Shared' : 'Share'}
</button>
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Vanilla:

```ts
import { createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const sharing = createExcelCollaboration();
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
sharing.follow(editor);
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'budget-2026' });
// later: sharing.release() stops following and keeps the room open; sharing.leave() leaves it.
```

## Theme and locale defaults

A defaults provider gives `theme`, `themeColors` and `locale` to every editor below it. Use it
when one setting should cover a whole page.

- **Precedence.** A prop on the editor wins over the provider, and the provider wins over the
  editor's own default (`auto` theme, `en` locale, no colour overrides).
- **An explicit `themeColors` replaces the provider's colours.** The two are not merged. Nested
  providers are merged colour by colour: an inner provider sets what it names and inherits the rest.
- **Live changes.** A change in the provider reaches a mounted editor as a prop change. Nothing
  remounts, so the open workbook, the selection and the undo history stay. A locale change loads
  that language's strings when they are needed.
- **A removed value resets.** If the provider stops giving a value, the editor goes back to its own
  default for that setting.
- **Without a provider**, a component passes its props on unchanged.
- **Several products.** The provider is not tied to Excel. Only the Excel packages read it in this
  release, so a Word or Visio editor below it is not affected yet.
- **Vanilla has no provider.** Set `theme` and `locale` in the options of each mount.

Providers and readers, by framework:

| Framework | Provider                                                              | Reader                                |
| --------- | --------------------------------------------------------------------- | ------------------------------------- |
| React     | `OfficeDefaultsProvider` (props `theme`, `themeColors`, `locale`)     | `useOfficeDefaults()`                 |
| Vue       | `OfficeDefaultsProvider` component or `provideOfficeDefaults(source)` | `useOfficeDefaults()`, a computed ref |
| Solid     | `OfficeDefaultsProvider` (the same props as React)                    | `useOfficeDefaults()`, an accessor    |
| Angular   | `provideOfficeDefaults(source)` in `providers`                        | `injectOfficeDefaults()`, a signal    |
| Svelte    | `setOfficeDefaults(source)` in a component's script                   | `getOfficeDefaults()`, a getter       |

React:

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from '@christophervr/xlsx-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Vue:

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>
```

Solid:

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from 'xlsx-solid-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Angular, in the application's providers. The source is a function, so a signal read inside it stays live:

```ts
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'xlsx-angular-viewer';

bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))],
});
```

Svelte, in a layout component. The getter keeps the values live:

```svelte
<script>
	import { setOfficeDefaults } from 'xlsx-svelte-viewer';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

## Replacing the open workbook

`replaceContent(bytes)` on `<xlsx-editor>` puts the bytes you pass (a `Uint8Array` or `ArrayBuffer`) into the open workbook as an edit. It resolves once the edit is applied. It rejects with an `AbortError`, and leaves the workbook as it was, when the edit is refused: the workbook is read-only, changed meanwhile or closed, or it is shared in a room (leave the room first).

An applied edit does not open a new file. The file name, the storage (including a file opened from a cloud provider), the read-only flag and the recovery data stay, so Save writes back to where the file came from. The workbook is marked as changed, the change events fire and no load event fires. The active sheet, the selection and the scroll position stay; the undo history starts over.

The assistant bridge uses this call for approved edits. An editor that a host registers without `replaceContent` gets the same edit as a document load, so its selection and undo history are lost.

## Assistant bridge

The assistant lets a model you run work on the open workbook. You bring the model. The bridge
does three things:

- `describe()` returns the tools as function-calling specs for your model.
- `call(name, { target, params })` runs one tool call. `target` is the editor's id, which
  defaults to `xlsx`.
- Each edit waits in `pending` until a person calls `approve(id)` or `reject(id)`. Read tools
  run at once.

A pending edit has an `id`, the `tool` and its `params`, the tool's `result` report, and the file
as `before` and `after` bytes for a diff.

The modes, set with the `mode` option:

- `review` (the default): every edit waits in `pending`.
- `auto`: edits apply at once.
- `read-only`: edits are refused. Reads still work.

A `policy` can only take rights away. Build it with `normalizeAiPolicy` from `ooxml-core/ai`, and
pass `null` or leave it out for no policy. A policy with `enabled: false` refuses edits. The
`tools` option serves a smaller list of tools. It is read once, when the first tool is described
or called.

**Options.** The options may be one reactive object that you change in place (Svelte `$state`, a Solid store, a Vue `reactive` object): the change takes effect at once. In plain JavaScript a changed object takes effect only when you pass it to `update()` or `configure()` again.

Edits for one editor run one at a time. While one waits for a person, the next call to that
editor waits too, so do not block your chat UI on `call` for an edit.

Changing `mode` to `read-only` rejects what is pending. Unmounting the editor or the calling
component, or replacing the editor, rejects what is pending too. The call then resolves with
`changed: false`.

React:

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

const assistantOptions = { mode: 'review' } as const;

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const assistant = useExcelAssistant(editor, assistantOptions);
	return (
		<>
			{assistant.pending.map((edit) => (
				<button key={edit.id} onClick={() => assistant.approve(edit.id)}>
					Apply {edit.tool}
				</button>
			))}
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
// Your model: const tools = await assistant.describe(); then, for each tool call it makes:
// await assistant.call('xlsx_set_cells', { target: 'xlsx', params: { sheetIndex: 0, cells: [{ address: 'B2', input: '=SUM(A1:A9)' }] } });
```

Vue:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelAssistant, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button
		v-for="edit in assistant.state.value.pending"
		:key="edit.id"
		@click="assistant.approve(edit.id)"
	>
		Apply {{ edit.tool }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid:

```tsx
import { createSignal, For } from 'solid-js';
import { createExcelAssistant, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const assistant = createExcelAssistant(handle, () => ({ mode: 'review' }));
	return (
		<>
			<For each={assistant.state().pending}>
				{(edit) => <button onClick={() => assistant.approve(edit.id)}>Apply {edit.tool}</button>}
			</For>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular:

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelAssistant, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		@for (edit of assistant.state().pending; track edit.id) {
			<button (click)="assistant.approve(edit.id)">Apply {{ edit.tool }}</button>
		}
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly assistant = injectExcelAssistant(this.editor, () => ({ mode: 'review' }));
}
```

Svelte:

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelAssistant } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const assistant = useExcelAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Apply {edit.tool}</button>
{/each}
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

Vanilla:

```ts
import { createExcelAssistant, mountEditor } from 'xlsx-vanilla-viewer';

const assistant = createExcelAssistant({ mode: 'review' });
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
assistant.follow(editor);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
```

### One chat over several editors

Create a shared bridge with `createAssistantBridge`, and pass it to each editor's assistant as
`bridge`. Give each editor its own `id`, because two editors of one format need distinct ids.
When a bridge is shared, its own `mode`, `policy` and `tools` apply, not the ones on each editor.
React:

```tsx
import {
	createAssistantBridge,
	useAssistantBridge,
	useExcelAssistant,
} from '@christophervr/xlsx-react-viewer';

const bridge = createAssistantBridge({ mode: 'review' });
// in the component:
useExcelAssistant(budgetRef, { bridge, id: 'budget' });
useExcelAssistant(forecastRef, { bridge, id: 'forecast' });
const chat = useAssistantBridge(bridge); // chat.pending lists the edits of both editors
```

### Limits

- **An approved edit changes the open workbook in place** (see [replacing the open workbook](#replacing-the-open-workbook)). The undo history starts over, so tell people this before they approve.
- **Shared documents refuse edits.** While the editor is shared in a room, an assistant edit is
  refused, because the edit would replace the room's document. The call rejects
  with a message that says to leave the room first. The edit is also refused when the workbook is read-only, changed meanwhile or closed. Reads still work.
- **The package has no chat panel and no model.** You build the chat, choose the model and send
  its requests. The bridge makes no network request.
