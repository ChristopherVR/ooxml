# Framework binding kit (`ooxml-ui/bindings`)

The code every product's framework adapters share: a product declares its element as a
contract, and the kit wires the element (events, forwarded props, the imperative handle) once for
every framework. Nothing here imports a framework or touches the DOM at import time. The summary
for users of the package is in [the ooxml-ui README](../../README.md#framework-binding-kit); this page is for
the product that defines a contract and the adapter that consumes it.

| Module                           | Exports                                                                                                                                                                                                                   |
| -------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `contract.ts`                    | `BindingContract`, `PropRule`, `EventRule`, `EventModel`, `ForwardPolicy`, `eventArgs`, `readOnlyChange`, `eventOptions`, `handlerOptions`, `contractOptions`, `angularOutputs`, `svelteHandlerName`, `angularOutputName` |
| `props.ts`                       | `pickProps`, `propKeys`                                                                                                                                                                                                   |
| `bind-element.ts`                | `bindElement`, `listenEvents`, `listenLifecycle`, `syncClassName`                                                                                                                                                         |
| `state.ts`                       | `StateSpec`, `StateStore`, `createStateStore`, `followStore`, `stateOf`, `attachState`, `BINDING_STATE`                                                                                                                   |
| `element-state.ts`               | `createElementState`, `readableState`, `handleState` (the `ooxml-ui/bindings/element-state` subpath)                                                                                                                      |
| `lifecycle.ts`                   | `LIFECYCLE_SLOTS`, `LifecycleMap`, `LifecycleRule`, `lifecycleRules`, `lifecycleOptionNames`, `lifecycleEmitName`                                                                                                         |
| `controller.ts`                  | `createBindingController` (mount, update, destroy, the handle and the state store of one binding)                                                                                                                         |
| `angular.ts`                     | `signalInputs`, `angularSignalOptions`, `signalInputDecorator`, `signalOutputDecorator` (components written with signal `input()`, `output()` and `model()`; the `ooxml-ui/bindings/angular` subpath)                     |
| `tracker.ts`                     | `createPropTracker`                                                                                                                                                                                                       |
| `equality.ts`                    | `shallowEqual`, `sameList`                                                                                                                                                                                                |
| `handle.ts`                      | `deferredHandle`, `installHandle`, `handleKeys`                                                                                                                                                                           |
| `handlers-within.ts`             | `handlersWithin` (handlers run in a wrapper such as Svelte's `untrack`; from `ooxml-ui/bindings/element-state`)                                                                                                           |
| `src-loader.ts`                  | `createSrcLoader`, `nameFromUrl`                                                                                                                                                                                          |
| `react.ts`, `vue.ts`, `solid.ts` | `createReactBinding` and `useBindingState`, `defineVueBinding` and `useBindingState`, `createSolidBinding` and `createBindingState` (the `ooxml-ui/bindings/react`, `/vue`, `/solid` subpaths)                            |
| `collaboration/`                 | `createEditorCollaboration`, `injectEditorCollaboration`, `teamsCollaboration` (see [section 4](#4-features-beside-an-editor))                                                                                            |
| `defaults/`                      | `resolveDefaults`, `liveDefaults`, `mergeDefaults`, `OFFICE_DEFAULT_RULES`, `angularDefaults`, `svelteDefaults`; the providers are in its `/react`, `/vue` and `/solid`                                                   |
| `assistant/`                     | `createAssistantBridge`, `createEditorAssistant`, `injectEditorAssistant`, `readAssistantOptions`                                                                                                                         |
| `follow/`                        | Internal: following the element behind a ref, handle or instance, shared by `collaboration` and `assistant`                                                                                                               |

React, Vue and Solid are optional peer dependencies, so a product that never imports a factory
does not need the framework installed. Angular components and Svelte components need their own
compilers, so each product keeps a small adapter for them, written over the same helpers.

## 1. Define the contract

A product's contract is one object of type `BindingContract<E, P, H, N, O>`:

- `E` is the element, `P` the props a framework passes, `H` the handle, `N` the element event
  names and `O` the handler option names.
- `props` lists every forwarded prop, in forwarding order. Each rule has a `forward` policy:
  `always` (written on every update), `changed` (written when the value changed since it was last
  written), `defined` (like `changed`, but an `undefined` prop is skipped, so a user's choice inside
  the element survives a re-render, for example a renamed file), or `manual` (the product's mount
  function writes it, for ordering or supersession). A rule may also give a `fallback`, a `same`
  comparison, an `initial` value counted as already written, and an `apply` function for a
  property that is not a plain assignment.
- `events` maps each element event to its handler option and arguments. `eventArgs.detail` is the
  default; `eventArgs.event` passes the event itself for a cancelable event; `eventArgs.field(name)`
  passes one field of the detail. A two-way prop is declared with a `model` (`readOnlyChange`
  mirrors the host's own switch, never a collaboration lock).
- `handle` has one entry per member of the handle: `get` (a property that throws before mount),
  `call` (a method that throws), `async` (a method that rejects), `optional-call` (a method that does
  nothing before mount) or `{ fallback }` (a property that reads the fallback before mount and after
  unmount, and the binding's live value on every access while mounted, so it suits state such as
  `dirty`). A member missing from `handle` is a compile error.
- `state` (optional) is the element's reactive snapshot, behind every framework's state hook:
  `read(element)` returns it, `events` names the element events after which it may have changed,
  `subscribe(element, onChange)` adds another change source (a controller's own subscription) and
  `same` decides when two snapshots are equal (default: shallow for objects). An unchanged
  snapshot keeps its identity, as `useSyncExternalStore` requires.
- `lifecycle` (optional) maps the standard callbacks every product offers under the same names
  (`onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onZoomChange`,
  `onSelectionChange`) onto element events: an event name, or `{ event, args }`. `onReady: 'mount'`
  means the binding calls `onReady(handle)` itself once mounted. A product's own handler names keep
  working beside them, and a slot its `events` already deliver under the same option is not wired
  twice.

```ts
export const EDITOR_CONTRACT: BindingContract<WordEditor, EditorProps, EditorHandle, Name, Option, WordState> = {
	props: { ... },
	events: { 'document-change': { option: 'onDocumentChange' }, ... },
	handle: { element: 'get', save: 'async', dirty: { fallback: false } },
	state: {
		read: (element) => ({ dirty: element.dirty, readOnly: element.readOnly, zoom: element.zoom }),
		events: ['dirty-change', 'readonly-change', 'zoom-change'],
	},
	lifecycle: {
		onReady: 'mount',
		onLoad: 'document-loaded',
		onDirtyChange: { event: 'dirty-change', args: eventArgs.field('dirty') },
		onZoomChange: 'zoom-change',
	},
};
```

Word's contract is the reference (`viewers/docx/packages/bindings/src/contract.ts`,
`EDITOR_CONTRACT`); its `contract-parity.test.ts` checks every adapter against it. Excel, Visio
and Teams follow the same shape (`viewers/xlsx/packages/bindings/src/contract.ts`,
`viewers/visio/packages/bindings/src/common.ts` (`VIEWER_CONTRACT`), `viewers/teams/packages/web-component/src/bindings-contract.test.ts`).

## 2. Wire the element

The product's mount function creates the element, then calls the kit:

```ts
const bound = bindElement(element, EDITOR_CONTRACT, () => options, {
	onEvent: (name) => recordWhatTheElementEmitted(name),
});
bound.update(options); // forwards every prop by its policy; `manual` props are skipped
// on teardown: bound.unlisten(); element.remove();
```

`bindElement` listens to every event in the contract (and every lifecycle slot it maps) and calls
the handler option read at event time (so the latest props win without re-binding). `update` forwards the props that changed.
Anything the kit does not own stays in the product's mount function around `update`: Word's
document model after collaboration, Excel's workbook bytes, Visio's revision-aware patches, the
`src` supersession. For a `src` prop, `createSrcLoader(load, report)` fetches the URL, names the
file from its last segment and drops a fetch that a newer `src`, new bytes or unmounting has
superseded.

## 3. Adapt it to each framework

Every adapter runs on `createBindingController({ handle, mount, contract })`: it mounts into a
host, forwards options, tears down (twice is harmless, and it may mount again, as React StrictMode
does), and keeps one handle and one state store for its whole life. The handle carries the store,
so a hook given only a ref or the handle finds it (`stateOf(handle)`); the store's snapshot is
`null` before mount and after unmount, and its subscribers survive a remount. The React, Vue and
Solid factories use it internally; vanilla, Angular and Svelte adapters call it directly.

- **React**: `createReactBinding({ displayName, handle, mount, options, host, contract })` returns a
  `forwardRef` component. It mounts once, forwards each render's props through `update` and
  exposes the deferred handle as its `ref`. `useBindingState(ref)` reads the state with
  `useSyncExternalStore`, keeping one subscription across re-renders and following the handle the
  ref holds after each commit:

  ```tsx
  export const WordEditor = createReactBinding({
  	displayName: 'WordEditor',
  	handle: EDITOR_CONTRACT.handle,
  	mount: mountEditor,
  	contract: EDITOR_CONTRACT,
  });
  export const useWordState = (ref: RefObject<EditorHandle | null>) =>
  	useBindingState<WordState>(ref);
  // const ref = useRef<EditorHandle>(null); const state = useWordState(ref);
  // <WordEditor ref={ref} onDirtyChange={setDirty} /> ... {state?.dirty && 'Unsaved'}
  ```

- **Vue**: `defineVueBinding({ name, props, contract, handle, mount, callbacks, options })` declares
  the props, kebab-case emits for every element event, camel-case emits for the lifecycle slots
  (`dirtyChange`, `load`, `ready`), `v-model` for modelled events and the handle on the template
  ref (`expose`). Vue's template refs read `get` members leniently before mount by default
  (`lenientGetters`); `onReady` receives the same handle, built with the same `handleOptions`.
  `useBindingState(templateRef)` returns a readonly `shallowRef`:

  ```ts
  const editor = ref<EditorHandle>();
  const state = useBindingState<WordState>(editor); // <WordEditor ref="editor" @dirty-change="..." />
  ```

- **Solid**: `createSolidBinding({ handle, mount, options, contract })` returns a function component
  that creates its host `<div>`, re-applies options reactively and hands the handle to the
  `editorRef` callback prop (`ref` names another). The handle reads the live binding, so after
  cleanup its members throw or read their fallback. `host(props)` returns the host's `style` and
  other attributes (an `aria-label`): they are kept in step in the browser and rendered escaped,
  with `class`, on the server. `createBindingState(handle)` is an accessor:

  ```tsx
  const [editor, setEditor] = createSignal<EditorHandle>();
  const state = createBindingState<WordState>(editor); // <WordEditor editorRef={setEditor} />
  ```

- **Angular**: `installHandle(prototype, spec, current)` defines the handle members on the component
  class, and `angularOutputs(contract, component)` emits each event as the output
  `angularOutputName(option)` (`onDocumentChange` becomes `documentChange`; a lifecycle slot
  `onDirtyChange` becomes `dirtyChange`), with the modelled output for `readOnly`. It drives
  `EventEmitter` and signal `output()` fields alike. A component written with signals reads its
  inputs with `angularSignalOptions(contract, this)` (signal `input()`s, `output()`s, and a
  `model()` for `[(readOnly)]`) and mirrors the state into a signal with `followStore`. A package
  not compiled by ngtsc adds the metadata the compiler would: `@SignalInput()` on each `input()`
  and `model()` (`const SignalInput = signalInputDecorator(Input)`), plus `@SignalOutput()` on each
  `output()` and `@SignalOutput('readOnlyChange')` on the model
  (`const SignalOutput = signalOutputDecorator(Output)`). Both helpers are aliases ngtsc does not
  recognise and do nothing when applied as standard decorators, so the same source also compiles
  ahead of time (Angular's own `@Output` on an `output()` is refused there, NG1050), and their
  type checks with or without `experimentalDecorators`:

  ```ts
  export class WordEditorComponent implements AfterViewInit, OnDestroy {
  	@SignalInput() @SignalOutput('readOnlyChange') readonly readOnly = model<boolean>(false);
  	@SignalInput() readonly locale = input<string>();
  	@SignalOutput() readonly documentChange = output<DocumentChange>();
  	@SignalOutput() readonly dirtyChange = output<boolean>();
  	private readonly host = viewChild.required<ElementRef<HTMLElement>>('host');
  	private readonly controller = createBindingController({
  		handle: EDITOR_CONTRACT.handle,
  		mount: mountEditor,
  		contract: EDITOR_CONTRACT,
  	});
  	/** The imperative handle; a parent reaches it with `viewChild(WordEditorComponent)`. */
  	readonly handle = this.controller.handle;
  	private readonly current = signal<WordState | null>(null);
  	readonly state = this.current.asReadonly();
  	private readonly stopState = followStore(this.controller.state, (value) =>
  		this.current.set(value),
  	);
  	constructor() {
  		effect(() => this.controller.update(angularSignalOptions(EDITOR_CONTRACT, this)));
  	}
  	ngAfterViewInit() {
  		this.controller.mount(
  			this.host().nativeElement,
  			untracked(() => angularSignalOptions(EDITOR_CONTRACT, this)),
  		);
  	}
  	ngOnDestroy() {
  		this.stopState();
  		this.controller.destroy();
  	}
  }
  ```

- **Svelte**: `svelteHandlerName(option)` gives the lower-case callback prop name
  (`onDocumentChange` becomes `ondocumentchange`, `onDirtyChange` becomes `ondirtychange`); the
  component's exports are the handle. State is a Svelte store, `readableState(controller.state)`
  (`$state` in markup, `fromStore(...).current` with runes).
  Svelte removes a block's elements while a block effect runs, where a host that writes `$state`
  gets `state_unsafe_mutation`: pass Svelte's `untrack` as the second argument of `readableState`,
  wrap the host's callbacks with `handlersWithin(untrack)(options)`, and subscribe to anything else
  through `untrack` too. This package ships no `.svelte.ts`
  files, so a product that wants a runes object wraps `createElementState` in its own:

  ```ts
  // word-state.svelte.ts
  export function useWordState(element: WordEditor) {
  	const source = createElementState(element, EDITOR_CONTRACT.state!);
  	let current = $state(source.current);
  	const stop = source.subscribe((value) => (current = value));
  	return {
  		get current() {
  			return current;
  		},
  		dispose() {
  			stop();
  			source.dispose();
  		},
  	};
  }
  ```

- **Vanilla**: call `createBindingController` (or `bindElement` directly) and return
  `{ update, destroy }` (the `MountedBinding` type); `controller.state.subscribe` and
  `getSnapshot` are the state.

  ```ts
  const editor = createBindingController({
  	handle: EDITOR_CONTRACT.handle,
  	mount: mountEditor,
  	contract: EDITOR_CONTRACT,
  });
  editor.mount(host, { onDirtyChange: (dirty) => (saveButton.disabled = !dirty) });
  const stop = editor.state.subscribe(() => render(editor.state.getSnapshot()));
  // later: stop(); editor.destroy();
  ```

`deferredHandle(spec, current, options)` builds the handle every adapter returns: each member
reads the binding that is mounted at call time, so one handle object serves the whole life of the
component. Before mount, `get` members throw the product's `message` option (Word uses
`Editor is not mounted`, unless `lenientGetters` is set), `call` members throw, `async` members reject, `optional-call` members do nothing and fallbacks
read their value.

## 4. Features beside an editor

Three optional features work on the handle (or a framework's ref to it) of any product. Each is an
entry of its own, with `/react`, `/vue` and `/solid` below it, so a product that uses none of them
downloads none. They are built apart from the other entries (`bindingFeatures` in
`tsup.config.ts`) and may be bundled twice on a page, so nothing in them relies on module identity.

### Collaboration (`ooxml-ui/bindings/collaboration`)

What a host's own Share button, status chip and people list need, for the Word, Excel and Visio
elements (anything that keeps the embedding contract of `ooxml-core/collab`):

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, peers, role, error, join, leave } = useEditorCollaboration(editor);
```

- `useEditorCollaboration` (React and Vue, where the state is the `state` ref),
  `createEditorCollaboration` (Solid, an accessor), `injectEditorCollaboration` (Angular, a signal;
  Angular's functions are passed in) and the controller `createEditorCollaboration()` with `follow`,
  `subscribe` and `getSnapshot` for Svelte and plain JavaScript.
- **The `collaboration` prop wins.** `owner` says who holds the room: `prop`, `join`, `editor` (the
  user, in the Share dialog) or `none`. `join` is refused while the prop or the user holds a room,
  and a prop set after a `join` takes the room over; clearing it does not bring the join back.
  `leave` ends a joined or user-shared room, never the prop's. A Share dialog that starts its room
  through the property marks the options it sets with `SHARED` (`collaboration/marks.ts`).
- `join` may be called before the editor is mounted, and a remounted editor joins again. It
  resolves once the room is open. Failures are in `error` too, so the promise may be ignored.
- Unmounting the component that called the hook does **not** leave the room: closing a side panel
  must not stop sharing. Unmounting the editor does.
- Teams has no room to join, so it gets `teamsCollaboration(state)`: `status`, `people`, `peers`,
  `role` and `readOnly` picked from its state snapshot, and no `join` or `leave`.

### Theme and locale defaults (`ooxml-ui/bindings/defaults`)

`OfficeDefaultsProvider` (React, Vue, Solid), `provideOfficeDefaults` (Vue, Angular),
`setOfficeDefaults` (Svelte) give `theme`, `themeColors` and `locale` to every product component
below; `useOfficeDefaults`, `injectOfficeDefaults` and `getOfficeDefaults` read them.

- A product opts in by wrapping its component: `withOfficeDefaults(component, rules)`. The rules map
  its props; Word and Excel use the default, `OFFICE_DEFAULT_RULES`, Visio maps the colour names.
- **An explicit prop wins**, as a whole: `themeColors` on a component is not merged with the
  provider's. Nested providers do merge, colour by colour, and inherit what they leave out.
- A change reaches mounted editors as a prop change: nothing remounts. A value the provider drops
  resets the editor to the rule's `rest`.
- Without a provider a wrapped component passes its props on untouched.
- The context is found through `globalThis` per copy of the framework, so products built apart
  share one provider. Two copies of React on a page have two, as everywhere in React.

### Assistant (`ooxml-ui/bindings/assistant`)

Bring your own assistant: the bridge serves the document tools of `ooxml-core/automation` for the
mounted editors and holds each edit until a person decides. It makes no network request and has no
model, provider or chat panel.

```tsx
const { pending, describe, call, approve, reject } = useEditorAssistant('docx', editor);
// describe() -> function-calling specs for your model; call(name, { target: 'docx', params })
// pending.map((edit) => <Diff {...edit} onAccept={() => approve(edit.id)} />)
```

- `mode` is `review` (default), `auto` or `read-only`; a `policy` (`normalizeAiPolicy` of
  `ooxml-core/ai`) can only take rights away. Teams drafts are always reviewed, also in `auto`.
- The options are read when they are given. A plain object changed in place takes effect only when
  it is given again (`update()` or `configure()`), so the mode that decides is always the one the state
  shows. A reactive object (Svelte `$state`, a Solid store, a Vue `reactive` object) is followed: an
  adapter that takes one reads it with `readAssistantOptions(options)`, which touches every property,
  so a change takes effect at once.
- The tools are a large bundle, loaded by the first `describe()` or `call()` with an editor mounted.
  `tools` serves a smaller list.
- Unmounting the editor or the calling component, replacing the editor and tightening to
  `read-only` reject what is pending. `call` then resolves with `changed: false`.
- Edits for one editor run one at a time: while one waits for a person, the next call to that
  editor waits too.
- For one chat over several editors create a bridge (`createAssistantBridge()`), pass it to each
  hook as `bridge` with a distinct `id`, and read it with `useAssistantBridge(bridge)`.
- An editor sharing through a live room refuses assistant edits where the edit would replace the
  room's document (Word and Excel); Visio merges the edit into the room. An applied edit changes the
  open document in place, and an editor registered without `replaceContent` gets it as a document
  load.

## 5. Tests

Each product has a parity test that reads its contract and checks every adapter's props, events and
handle members against it, so an adapter cannot drift from the contract. A change to the kit
itself is covered by `bindings.test.ts` (policies, handlers, contract mapping, the handle and the
source loader), `frameworks.test.ts` (the React, Vue and Solid factories), `state.test.ts` (the
state store, lifecycle slots, the controller and the Angular helpers) and
`state-frameworks.test.ts` (each framework's state hook, StrictMode and cleanup) in this folder.
The features have their controllers' tests beside them; `test-support/follow-frameworks.test.ts`
and `defaults/frameworks.test.ts` run every framework's half over a small demo product, and
`test-support/features.ssr.test.ts` renders them on a server.
