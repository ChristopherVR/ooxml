// `ooxml-ui/bindings`: the framework-neutral kit every product's framework adapters are built on
// (Word, Excel, Visio, Teams). No framework imports and no DOM work at import time. The React, Vue
// and Solid component factories (and their state hooks) are the `/react`, `/vue` and `/solid`
// subpaths; the vanilla, Angular and Svelte helpers are here.
export {
	angularOutputName,
	angularOutputs,
	contractOptions,
	eventArgs,
	eventNames,
	eventOptions,
	handlerOptions,
	optionNames,
	pickProps,
	propKeys,
	readOnlyChange,
	svelteHandlerName,
	type AnyContract,
	type BindingContract,
	type EventModel,
	type EventRule,
	type ForwardPolicy,
	type MountedBinding,
	type PropRule,
} from './contract';
export {
	bindElement,
	listenEvents,
	listenLifecycle,
	syncClassName,
	type BindElementOptions,
	type BoundElement,
	type Unlisten,
} from './bind-element';
export {
	angularSignalOptions,
	signalInputDecorator,
	signalInputs,
	signalOutputDecorator,
} from './angular';
export type { FieldDecorator } from './angular';
export {
	createBindingController,
	type BindingController,
	type BindingControllerConfig,
	type ControllerContract,
} from './controller';
export { sameList, shallowEqual, type Equality } from './equality';
export {
	LIFECYCLE_SLOTS,
	lifecycleEmitName,
	lifecycleOptionNames,
	lifecycleRules,
	readyOnMount,
	type LifecycleMap,
	type LifecycleRule,
	type LifecycleSlot,
} from './lifecycle';
export {
	BINDING_STATE,
	attachState,
	createElementState,
	createStateStore,
	followStore,
	handleState,
	readableState,
	stateOf,
	type ElementState,
	type ElementStateStore,
	type ReadableState,
	type StateSpec,
	type StateStore,
} from './state';
export {
	deferredHandle,
	handleKeys,
	installHandle,
	type DeferredHandleOptions,
	type HandleMember,
	type HandleSpec,
} from './handle';
export { createSrcLoader, nameFromUrl, type SrcLoader } from './src-loader';
export { createPropTracker, type PropTracker } from './tracker';
// Whether two `fonts` values (every product's host font files) register the same faces.
export { sameHostFonts } from '../fonts/host-font-keys';
