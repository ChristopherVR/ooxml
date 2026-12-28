# Collaboration, defaults and the assistant

Three optional features work beside the Word editor in every framework package: collaboration hooks for your own Share button and people list, a theme and locale provider for a whole page, and an assistant bridge that serves the document tools to a model you bring. Each is a separate import, so an application that uses none of them does not load them. The [framework bindings](/bindings) page lists the props and events; this page covers the three features.

The package ships no chat panel and no model provider. The assistant bridge makes no network request of its own. Collaboration connects to the room server you name, as described on [Collaboration](/collaboration).

## Collaboration hooks

The hooks show the room the editor is in. They do not replace the `collaboration` prop; they set it for you, or read it.

The state has these fields:

| Field     | Meaning                                                                                                                  |
| --------- | ------------------------------------------------------------------------------------------------------------------------ |
| `active`  | The document is shared in a room.                                                                                        |
| `roomId`  | The room name, when there is one.                                                                                        |
| `status`  | `off` when not sharing; otherwise the connection status.                                                                 |
| `synced`  | The first exchange with the room has finished.                                                                           |
| `role`    | This window's role, when the session has one. `viewer` is read-only.                                                     |
| `owner`   | Who holds the room: `none`, `prop` (the `collaboration` prop), `join` (your `join` call) or `editor` (the Share dialog). |
| `peers`   | Everybody in the room but this window.                                                                                   |
| `mounted` | The editor is on the page.                                                                                               |
| `joining` | `join` was called and the room is not open yet.                                                                          |
| `error`   | Why the last join failed, or why sharing stopped. Cleared by `join` and `leave`.                                         |

The commands are `join(options)`, `leave()` and `reconnect()`. `join` takes the same options as the `collaboration` prop (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc` or `session`). It resolves once the room is open, and it also writes any failure to `error`, so the promise may be ignored. `leave()` ends a room that the hook opened, or one the person started in the Share dialog (owner `editor`). It returns `false`, and changes nothing, when there is no such room or when the `collaboration` prop holds it. `reconnect()` restarts the connection and keeps the document; it returns `false` when the document is not shared.

**The `collaboration` prop wins.** `join` is refused while the prop or the Share dialog holds a room. A prop set after a `join` takes the room over. Clearing the prop does not bring the join back.

**Mounting and unmounting.** `join` may be called before the editor is mounted; it waits for the editor. A remounted editor joins its room again. Unmounting the component that calls the hook does not leave the room, so closing a side panel does not stop sharing. Unmounting the editor does leave a room that the prop, `join` or the Share dialog opened. A session started with `startYjsCollaboration` is not left. Pass the building blocks' handle (`handle: ref` in the options of `useViewerBuildingBlocks`) and the collaboration and assistant hooks accept it too: they follow its canvas through mount, unmount and remount.

Examples:

React, with `useWordCollaboration` from `docx-react-viewer`:

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, peers, error, join, leave } = useWordCollaboration(editor);
<WordEditor ref={editor} />;
<button onClick={() => join({ roomId: 'report-1' })}>Share</button>;
```

Vue, with `useWordCollaboration` from `docx-vue-viewer`. `state` is a readonly ref:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { useWordCollaboration, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join, leave } = useWordCollaboration(editor);
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Share</button>
	<p>{{ state.status }}</p>
</template>
```

Solid, with `createWordCollaboration` from `docx-solid-viewer`. The handle comes from `editorRef`, and `state` is an accessor:

```tsx
const [editor, setEditor] = createSignal<EditorHandle>();
const sharing = createWordCollaboration(editor);
<WordEditor editorRef={setEditor} />;
<button onClick={() => sharing.join({ roomId: 'report-1' })}>Share</button>;
<p>{sharing.state().status}</p>;
```

Angular, with `injectWordCollaboration` from `docx-angular-viewer`. Call it in an injection context, such as a field initialiser. `state` is a signal:

```ts
export class ShareComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	share() {
		void this.sharing.join({ roomId: 'report-1' });
	}
}
```

Svelte, with `useWordCollaboration` from `docx-svelte-viewer/runes`. Pass a getter for the element. `state` is a getter:

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordCollaboration } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const sharing = useWordCollaboration(() => editor?.element);
</script>

<WordEditor bind:this={editor} />
<button onclick={() => sharing.join({ roomId: 'report-1' })}>Share</button>
<p>{sharing.state.status}</p>
```

Vanilla JavaScript, with `createWordCollaboration` from `docx-vanilla-viewer`. Follow the mounted editor, then subscribe to its state:

```js
const sharing = createWordCollaboration();
sharing.follow(editor); // the handle from mountEditor, or the <docx-editor> element
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'report-1' });
// when the page no longer needs it:
sharing.release();
```

## Theme and locale defaults

A provider sets `theme`, `themeColors` and `locale` for every component below it. Without a provider, each component uses its own props. Vanilla JavaScript has no provider: pass `theme` and `locale` in each mount's options.

Each framework has its own form:

| Framework | Provide                                                        | Read                     |
| --------- | -------------------------------------------------------------- | ------------------------ |
| React     | `<OfficeDefaultsProvider theme locale themeColors>`            | `useOfficeDefaults()`    |
| Vue       | `provideOfficeDefaults(source)`, or `<OfficeDefaultsProvider>` | `useOfficeDefaults()`    |
| Solid     | `<OfficeDefaultsProvider theme locale themeColors>`            | `useOfficeDefaults()`    |
| Angular   | `provideOfficeDefaults(source)` in `providers`                 | `injectOfficeDefaults()` |
| Svelte    | `setOfficeDefaults(source)` while a component initialises      | `getOfficeDefaults()`    |

**Precedence.** An explicit prop on a component wins, as a whole: a `themeColors` prop is not merged with the provider's. Nested providers merge colour by colour, and each one inherits the values it leaves out. A component outside any provider gets its props unchanged.

**Live changes.** A change reaches mounted editors as a prop change, so nothing remounts. A value the provider drops resets the editor to the rule's default. Angular and Vue accept a function or a ref, and Svelte accepts a getter; each one is followed, so it may read signals or `$state`.

**Several products.** The same provider serves the components of every Office product that opts in. Word and Excel use the default rules; Visio maps its own colour names. Products built apart share one provider, because the context is found through `globalThis` for each copy of the framework.

Examples:

React:

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Vue, with the component form:

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Solid:

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Angular, in `bootstrapApplication` or a route:

```ts
providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))];
```

Svelte, in the parent component. Call it while the component initialises:

```svelte
<script lang="ts">
	import { setOfficeDefaults } from 'docx-svelte-viewer';
	let theme = $state<'light' | 'dark'>('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

Vanilla JavaScript, per mount:

```js
mountEditor(container, { theme: 'dark', locale: 'de' });
```

## Replacing the open document

`replaceContent(bytes)` on `<docx-editor>` puts the bytes you pass (a `Uint8Array` or `ArrayBuffer`) into the open document as an edit. It resolves once the edit is applied. It rejects with an `AbortError`, and leaves the document as it was, when the edit is refused: the document is read-only, changed meanwhile or closed, or it is shared in a room (leave the room first).

An applied edit does not open a new file. The file name, the storage (including a file opened from a cloud provider), the read-only flag and the recovery data stay, so Save writes back to where the file came from. The document is marked as changed, the change events fire and no load event fires. The selection and scroll position stay; the undo history starts over.

The assistant bridge uses this call for approved edits. An editor that a host registers without `replaceContent` gets the same edit as a document load, so its selection and undo history are lost.

## Assistant bridge

The assistant bridge is for an assistant you bring. It serves the document tools of the automation layer for the mounted editors. You send the tool descriptions to your model, run the tool calls it makes, and show the edits that wait for a person.

- `describe()` returns the tools as function-calling specs. Each one requires a `target`.
- `call(name, { target, params })` runs one tool. For an edit, the call resolves once the edit is decided and applied. `changed` says whether the document changed.
- `pending` lists the edits that wait for a person, oldest first. `approve(id)` applies one; `reject(id)` discards it. Both return `false` when the edit is no longer pending.
- `running` counts the calls that have not finished, including those that wait for a person. `error` holds why the last call failed.

The `target` is the editor's id. It defaults to the format, so a Word editor is `docx`. Pass `id` to the hook to name it another way.

**Modes.** `mode` is `review` (the default), `auto` or `read-only`.

- `review` holds every edit in `pending`.
- `auto` applies edits straight away.
- `read-only` refuses edits.

A `policy` (from `normalizeAiPolicy` in `ooxml-core/ai`) can only take rights away from the mode. The `tools` option serves a smaller list than the default bundle. The bundle covers every Word, Excel and Visio tool; it is loaded by the first `describe()` or `call()`.

**Options.** The options may be one reactive object that you change in place (Svelte `$state`, a Solid store, a Vue `reactive` object): the change takes effect at once. In plain JavaScript a changed object takes effect only when you pass it to `update()` or `configure()` again.

**Limits.**

- Calls for one editor run one at a time. While one edit waits for a person, the next call to that editor waits too.
- An approved edit changes the open document in place (see [replacing the open document](#replacing-the-open-document)).
- A Word editor that is shared in a room refuses assistant edits, because the edit would replace the room's document. Leave the room first.
- Unmounting the editor or the component that calls the hook rejects what is pending. Replacing the editor does the same. Tightening `mode` to `read-only` rejects what is pending too.

**One chat over several editors.** Create one bridge with `createAssistantBridge()` and pass it to each hook as `bridge`, with a distinct `id` for each editor. When a bridge is passed, its own `configure` decides `mode`, `policy` and `tools`, not the hook's options. Read the bridge's state with `useAssistantBridge(bridge)` in React or Vue, or `createAssistantBridgeState(bridge)` in Solid.

Examples:

React, with `useWordAssistant` from `docx-react-viewer`:

```tsx
function Assistant() {
	const editor = useRef<EditorHandle>(null);
	// send describe() to your model; run its calls with call(name, { target: 'docx', params })
	const { pending, approve } = useWordAssistant(editor, { mode: 'review' });
	return (
		<>
			<WordEditor ref={editor} />
			{pending.map((edit) => (
				<button key={edit.id} onClick={() => approve(edit.id)}>
					Accept {edit.tool}
				</button>
			))}
		</>
	);
}
```

Vue, with `useWordAssistant` from `docx-vue-viewer`. `state` is a readonly ref:

```ts
const editor = ref<EditorHandle>();
const { state, describe, call, approve, reject } = useWordAssistant(editor, { mode: 'review' });
// state.value.pending lists the edits that wait for a person
```

Solid, with `createWordAssistant` from `docx-solid-viewer`. `options` is an accessor, and `state` is an accessor:

```ts
const [editor, setEditor] = createSignal<EditorHandle>();
const assistant = createWordAssistant(editor, () => ({ mode: 'review' }));
// assistant.state().pending lists the edits that wait for a person
```

Angular, with `injectWordAssistant` from `docx-angular-viewer`, in an injection context. `state` is a signal:

```ts
export class AssistantComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
	// this.assistant.state().pending lists the edits that wait for a person
}
```

Svelte, with `useWordAssistant` from `docx-svelte-viewer/runes`. Pass a getter for the element and, optionally, a getter for the options:

```svelte
<script lang="ts">
	import { useWordAssistant } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Accept {edit.tool}</button>
{/each}
```

Vanilla JavaScript, with `createWordAssistant` from `docx-vanilla-viewer`. Follow the mounted editor, then read its snapshot:

```js
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(editor); // the handle from mountEditor, or the <docx-editor> element
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// name and params come from your model's tool call; the descriptions come from describe()
const result = await assistant.call(name, { target: 'docx', params });
assistant.approve(assistant.getSnapshot().pending[0].id);
// when the page no longer needs it:
assistant.release();
```

The vanilla helper is also the one to use with a plain `<docx-editor>` element, which has no framework hook.
