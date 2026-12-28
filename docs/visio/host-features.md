# Collaboration, defaults and the assistant

Three features sit beside the viewer in every binding: hooks for sharing a drawing in a room, a
provider for the page's theme, colours and language, and a bridge for your own assistant. Each one
is optional. The viewer works the same without them.

The packages ship no chat panel and no model provider. The assistant makes no network request of
its own: your code sends its tools to your model and decides what to do with each result. Sharing
connects only when you call `join` or set the `collaboration` option.

The examples use the React, Vue, Solid, Angular, Svelte and vanilla packages. Each framework page
shows the same calls in its own style: [React](/frameworks/react), [Vue](/frameworks/vue),
[Solid](/frameworks/solid), [Angular](/frameworks/angular), [Svelte](/frameworks/svelte) and
[Vanilla JavaScript](/frameworks/vanilla).

## Collaboration hooks

The collaboration hook follows one viewer and returns its sharing state with three commands:

- `join(options)` shares the open drawing in a room. The options are the collaboration options
  of the viewer (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc`, `session`, `user`). The
  promise resolves when the room opens. It rejects when the `collaboration` prop already holds a
  room, or when the room cannot be opened. The failure is also in `error`, so you may ignore the
  promise.
- `leave()` ends the room that `join` opened, or one the person started in the Share dialog (owner `editor`), and forgets it. It returns `false` and changes nothing when there is no such
  room, or when the `collaboration` prop holds it. Clear the prop to leave in that case.
- `reconnect()` restarts the connection and keeps the document and the changes not yet sent. It
  returns `false` when the drawing is not shared.

The state has these fields: `status` (`off` when not sharing, otherwise the connection status),
`owner` (`none`, `prop`, `join` or `editor`), `peers` (everybody but this window), `people` (this
window first), `role` (`owner`, `collaborator` or `viewer`), `synced`, `roomId`, `active`, `error`,
`mounted` and `joining`.

Rules that hold for every framework:

- The `collaboration` prop wins over `join`. While the prop holds a room, `join` is refused and the
  prop is left alone. A prop set after a `join` takes over the room.
- Unmounting the component that calls the hook does not leave the room. When the viewer mounts
  again, the hook joins the same room again.
- Pass the viewer's reference to the hook, not its current value. In React, `ref.current` is `null`
  on the first render.

```tsx
// React
const ref = useRef<ViewerHandle>(null);
const sharing = useVisioCollaboration(ref);
void sharing.join({ roomId: 'plan', serverUrl: 'wss://example.com/collab' });
```

```vue
<!-- Vue -->
<script setup lang="ts">
const viewer = ref<ViewerHandle | null>(null);
const { state, join, leave, reconnect } = useVisioCollaboration(viewer);
</script>
```

```tsx
// Solid
const [handle, setHandle] = createSignal<ViewerHandle>();
const sharing = createVisioCollaboration(handle);
sharing.join({ roomId: 'plan' });
```

```ts
// Angular, in a field initialiser (an injection context)
readonly viewer = viewChild.required(VisioViewerComponent);
readonly sharing = injectVisioCollaboration(this.viewer);
// this.sharing.state().status, this.sharing.join({ roomId: 'plan' })
```

```svelte
<!-- Svelte, with the runes helpers -->
<script lang="ts">
	import type { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';
	let viewer: VisioViewer | undefined = $state();
	const sharing = useVisioCollaboration(() => viewer);
</script>
```

```js
// Vanilla JavaScript, or a <visio-viewer> element
const sharing = createVisioCollaboration();
sharing.follow(viewer); // a createVisioViewer result, or the element
sharing.subscribe(() => render(sharing.getSnapshot()));
sharing.join({ roomId: 'plan' });
```

## Theme and locale provider

One provider sets the theme, the colours and the language for every Office component below it,
whether a Word, Excel or Visio component. The provider takes three values:

- `theme`: `'light'`, `'dark'` or `'auto'`, which follows the page.
- `themeColors`: colours by their shared names (`background`, `card`, `primary`, `ring` and so on).
  A nested provider merges them one colour at a time.
- `locale`: a BCP 47 tag such as `de` or `zh-CN`.

Precedence, from the strongest:

1. A value set on the component itself (an explicit prop) always wins.
2. The nearest provider gives the value.
3. A provider further out gives the value when the nearer one leaves it out. A nested provider
   inherits what it does not set.
4. Without any value the viewer keeps its own default. For Visio that default is `theme` `auto`,
   no colour overrides, and `locale` empty. An empty locale follows File > Options, then `lang`,
   the page and the browser. The provider does not set `en` for you, so a German page keeps a
   German viewer when the provider gives only a theme.

A change to the provided values reaches the viewer at once. The viewer keeps its element and its
open drawing, so it is not mounted again. Each framework takes the values in its own way: a
getter, a signal or a ref.

The shared colour names map onto Visio's colours as follows:

| Shared name         | Visio colour |
| ------------------- | ------------ |
| `background`        | `background` |
| `card`              | `surface`    |
| `secondary`         | `secondary`  |
| `foreground`        | `ink`        |
| `mutedForeground`   | `muted`      |
| `border`            | `border`     |
| `primary`           | `accent`     |
| `primaryForeground` | `accentInk`  |
| `primaryInk`        | `accentText` |
| `accent`            | `accentSoft` |
| `ring`              | `focus`      |
| `destructive`       | `danger`     |

Names not in this table are ignored by Visio.

```tsx
// React and Solid: wrap the part of the page that needs the values
<OfficeDefaultsProvider theme="dark" locale="de">
	<VisioViewer ref={ref} />
</OfficeDefaultsProvider>
```

```vue
<!-- Vue: the provider is a component; provideOfficeDefaults is the composable -->
<OfficeDefaultsProvider :theme="theme" :locale="locale">
	<VisioViewer ref="viewer" />
</OfficeDefaultsProvider>
```

```ts
// Angular: in the providers of the application, or of a route or component
bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte
<!-- Svelte: in a layout component, with a getter so changes arrive live -->
<script lang="ts">
	import { setOfficeDefaults } from 'visio-svelte-viewer';
	let { theme, locale, children } = $props();
	setOfficeDefaults(() => ({ theme, locale }));
</script>

{@render children()}
```

```js
// Vanilla JavaScript has no provider tree: set theme, themeColors and locale on each viewer
createVisioViewer(host, { theme: 'dark', locale: 'de' });
```

## Replacing the open drawing

`replaceContent(bytes)` on `<visio-viewer>` puts the bytes you pass (a `Uint8Array` or `ArrayBuffer`) into the open drawing as an edit. It resolves once the edit is applied. It rejects with an `AbortError`, and leaves the drawing as it was, when the edit is refused: the drawing is read-only, changed meanwhile or closed. A shared drawing does not refuse it; the edit is merged into the room.

An applied edit does not open a new file. The file name, the storage (including a file opened from a cloud provider), the read-only flag and the recovery data stay, so Save writes back to where the file came from. The drawing is marked as changed, the change events fire and no load event fires. The page, zoom and layer visibility stay, and the edit is one undo step, except in a drawing with macros, where the undo history starts over.

The assistant bridge uses this call for approved edits. An editor that a host registers without `replaceContent` gets the same edit as a document load.

## Assistant bridge

The assistant bridge gives your own assistant the document tools of the viewer. You bring the
model. The bridge does three things:

- `describe()` returns the tools as function-calling specifications. Each one needs a `target`. For
  a Visio viewer the target is `visio`, unless you set another `id`.
- `call(name, { target, params })` runs one tool call. A read returns its result at once. An edit
  waits in `pending` until a person decides.
- `approve(id)` applies a pending edit, and `reject(id)` discards it. A rejected edit comes back
  with `changed: false` and `result.discarded: true`.

Calls for one viewer run one at a time. While an edit waits for a decision, the next call for that
viewer waits as well. Do not block your chat interface on `call`: show the pending edit and let
the person decide.

Three modes decide what happens to an edit:

- `review` (the default) holds every edit in `pending`.
- `auto` applies edits straight away.
- `read-only` refuses edits.

The `policy` option takes a policy made by `normalizeAiPolicy` from `ooxml-core/ai`. A policy can
only take rights away. When it turns editing or the assistant off, the mode becomes `read-only`.
Without a policy the mode you choose stands.

**Options.** The options may be one reactive object that you change in place (Svelte `$state`, a Solid store, a Vue `reactive` object): the change takes effect at once. In plain JavaScript a changed object takes effect only when you pass it to `update()` or `configure()` again.

Unmounting the component that calls the assistant hook rejects what is pending for that viewer.

When one chat should cover several editors, create one bridge with `createAssistantBridge(options?)`
and pass it to each viewer's hook as the `bridge` option. Two viewers of the same format on one
bridge need different `id` values, or the second one cannot be opened.

```tsx
// React
const assistant = useVisioAssistant(ref, { mode: 'review' });
const tools = await assistant.describe(); // give these to your model
// For each call your model makes, name the tool it chose:
const result = await assistant.call(toolName, { target: 'visio', params });
// assistant.pending lists the edits; approve(id) applies one, reject(id) discards it
```

```vue
<script setup lang="ts">
const { state, describe, call, approve, reject } = useVisioAssistant(viewer, { mode: 'review' });
// state.value.pending lists the edits that wait for a decision
</script>
```

```tsx
// Solid
const assistant = createVisioAssistant(handle, () => ({ mode: 'review' }));
// assistant.state().pending lists the edits; assistant.approve(id) applies one
```

```ts
// Angular, in an injection context
readonly assistant = injectVisioAssistant(this.viewer, () => ({ mode: 'review' }));
// this.assistant.state().pending lists the edits
```

```svelte
<!-- Svelte, with the runes helpers -->
<script lang="ts">
	import { useVisioAssistant } from 'visio-svelte-viewer/runes';
	const assistant = useVisioAssistant(
		() => viewer,
		() => ({ mode: 'review' }),
	);
</script>

<!-- assistant.state.pending lists the edits -->
```

```js
// Vanilla JavaScript
const assistant = createVisioAssistant({ mode: 'review' });
assistant.follow(viewer);
const tools = await assistant.describe();
const { pending } = assistant.getSnapshot();
assistant.release(); // rejects what is pending
```

### Limits

- The packages ship no chat panel and no model provider, and the assistant makes no network
  request. Your code makes every request.
- An approved edit changes the open drawing in place (see [replacing the open drawing](#replacing-the-open-drawing)).
- In `review` mode an edit is not applied until someone approves it. In `auto` it is applied at once.
- The tools are the Visio document tools of `ooxml-core/automation`.

## Related

- [Framework bindings](/bindings): the shared contract and each binding's props.
- [Collaboration](/collaboration): the room, the server and the sharing state.
- [Theming](/theming): the `--office-*` tokens that the viewer follows.
