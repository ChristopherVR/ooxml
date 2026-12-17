# @christophervr/visio-viewer-bindings

**Private source for the six native framework adapters of the Visio viewer. It is not published to npm.**

`bun run build:packages` (in `viewers/visio`) bundles each entry point into its framework distribution under `packages/{react,vue,angular,svelte,solid,vanilla}`, and those packages are what is published. Install one of them instead; see the [Visio viewer README](../../README.md) and the [bindings guide](../../../../docs/visio/bindings.md).

## Entry points

| Export path | File                     | Native surface                                                                                                                                                             |
| ----------- | ------------------------ | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `./vanilla` | `src/vanilla.ts`         | `createVisioViewer` (controller object), `mountViewer`, `createViewerBuildingBlocks`                                                                                       |
| `./react`   | `src/react.ts`           | `VisioViewer` (`forwardRef`), `useVisioViewerState`                                                                                                                        |
| `./vue`     | `src/vue.ts`             | `VisioViewer` (props, emits, exposed handle), `useVisioViewerState`                                                                                                        |
| `./angular` | `src/angular.ts`         | `VisioViewerComponent` (`visio-viewer-host`: `@Input`, `EventEmitter`), `VisioViewerSignalsComponent` (`visio-viewer-signals`: `input()`, `output()`), both with `state()` |
| `./svelte`  | `src/VisioViewer.svelte` | `VisioViewer` (handle methods, `getHandle()`, `getState()`), `useVisioViewerState`                                                                                         |
| `./solid`   | `src/solid.tsx`          | `VisioViewer` (`viewerRef`), `createVisioViewerState`                                                                                                                      |

Import a specific entry point so a host never loads an unrelated framework runtime. `src/building-blocks.ts`, `src/vanilla-building-blocks.ts` and `src/toolbar-controls.ts` hold the framework-neutral parts of the composable building blocks, and `src/vanilla-viewer.ts` the vanilla controller.

## Lifecycle surface every adapter offers

| Capability                                      | React                      | Vue                             | Angular                         | Svelte                              | Solid                            | Vanilla                         |
| ----------------------------------------------- | -------------------------- | ------------------------------- | ------------------------------- | ----------------------------------- | -------------------------------- | ------------------------------- |
| Handle (24 members of `VIEWER_CONTRACT.handle`) | `ref`                      | template ref (`expose`)         | component instance              | `bind:this` methods, `getHandle()`  | `viewerRef`                      | the instance                    |
| Reactive state                                  | `useVisioViewerState(ref)` | `useVisioViewerState(ref)`      | `state` signal                  | `useVisioViewerState`, `getState()` | `createVisioViewerState(handle)` | `getState()`, `subscribe()`     |
| Lifecycle slots (`onReady`, `onLoad`...)        | `on*` props                | `@ready` and kebab emits        | `(ready)` and outputs           | `on*` props                         | `on*` props                      | `on*` options                   |
| Events                                          | `events` map               | `events` map and emits          | `events` map and outputs        | `events` map                        | `events` map                     | `events`, `on*` slots, `on()`   |
| `dirty-change`, `mode-change`                   | `events`                   | `@dirty-change`, `@mode-change` | `(dirtyChange)`, `(modeChange)` | `events`                            | `events`                         | `onDirtyChange`, `onModeChange` |
| `theme`, `themeColors`                          | props                      | props                           | inputs                          | props                               | props                            | options, `setTheme()`           |
| Cleanup                                         | unmount                    | unmount                         | `ngOnDestroy`                   | unmount                             | owner disposal                   | `destroy()`                     |

The building blocks of every framework share one session (`createBuildingBlockSession`, except React's hook, which owns its controller) and one event mapping (`buildingBlockEvents`): `onDocumentChange`, `onDirtyChange`, `onModeChange` and `onDocumentError`. Their `toolbarProps.actions` comes from `describeDiagramActions` in `ooxml-ui/visio`: availability plus a failure code for every action.

## How the adapters fit together

- `src/contract.ts` holds the Visio contract and `src/common.ts` mounts with it (a dropped `readOnly`, `theme` or `themeColors` is reset, not left behind): `VIEWER_CONTRACT` (every property is forwarded manually, the handle members and their kinds), `mountFrameworkViewer` (sends only changed properties as revision-aware patches, so a re-render never undoes an imperative load or the user's zoom), the contract's `state` (the controller's snapshot and `subscribe`, which the kit's state store follows across remounts) and `lifecycle` (the standard slots, wired once by `listenLifecycle` in `mountFrameworkViewer`; `viewerStateSource` remains as a compatibility wrapper over the store) and `withEventEmitter` (calls the `events` callback first, so `false` can cancel `file-command`, then emits the native output).
- The property and event keys come from `src/core/visio/ui/contract.ts` (`propertyKeys`, `eventKeys`); the viewer itself is `<visio-viewer>` in `ooxml-ui/visio` (`src/ui/src/visio`).
- React, Vue and Solid are built from the shared factories in `ooxml-ui/bindings` (`createReactBinding`, `defineVueBinding`, `createSolidBinding`); Angular and Svelte run on its `createBindingController`, and Angular installs its handle members from the contract. `src/viewer-state.svelte.ts` is the Svelte runes helper.
- A fix in one adapter almost always belongs in all six: change `common.ts` or the shared element where possible, and add the regression to each adapter's tests.

## Checks

From `viewers/visio` (after `bun install` at the repository root):

```sh
bun run check:bindings   # TypeScript, svelte-check, jsdom and SSR tests in this package
```

`tests/contract-parity.test.ts` checks that every adapter receives every property, reports every event through the callback map and its native output, and exposes every handle member. `tests/lifecycle-slots.test.ts` checks that every lifecycle slot fires once per event in each adapter and that each state accessor reads the contract's store; `tests/lifecycle-events.test.ts` checks `theme`, `themeColors`, `dirty-change` and `mode-change` through each adapter's native surface and the vanilla controller, and `tests/building-block-lifecycle.test.ts` the building blocks' transition callbacks and `actions`. Other tests cover React StrictMode, state subscriptions across remounts, prop diffing, retained handles rejecting after unmount, server imports and React/Vue hydration. They run in jsdom; real-browser behaviour is covered by the Playwright suites in `e2e/visio/` (`bun run test:browser`). Angular server rendering and Solid/Svelte hydration are not verified.
