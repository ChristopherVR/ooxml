// `ooxml-ui/bindings/vue`: one Vue component per product, generated from its contract: the props
// it declares, kebab-case emits for every element event, `v-model` for modelled events
// (`v-model:readOnly`) and the handle on the template ref (`expose`).
import {
	defineComponent,
	h,
	onBeforeUnmount,
	onMounted,
	ref,
	shallowRef,
	watch,
	type ComponentObjectPropsOptions,
} from 'vue';
import { pickProps, type AnyContract, type MountedBinding } from './contract';
import { createBindingController, type ControllerContract } from './controller';
import { deferredHandle, type DeferredHandleOptions, type HandleSpec } from './handle';
import { lifecycleEmitName, lifecycleOptionNames } from './lifecycle';
import { attachState } from './state';

export { useBindingState } from './vue-state';

type Emit = (event: string, ...args: unknown[]) => void;

export interface VueBindingConfig<PO, O, B, H, E = unknown, S = unknown> {
	name: string;
	/** Vue's runtime prop declarations (types, Boolean casting, defaults). */
	props: PO;
	/** Generates the emits and the default mount options. */
	contract: Pick<AnyContract, 'props' | 'events'>;
	/** Options that are not element events, emitted under their own name (`{ ready: 'onReady' }`). */
	callbacks?: Readonly<Record<string, string>>;
	/** Replaces the generated emits. */
	emits?: readonly string[];
	handle: HandleSpec<H>;
	/** Default `{ lenientGetters: true }`: a template may read `element` before mount. */
	handleOptions?: DeferredHandleOptions;
	mount(host: HTMLElement, options: O): B;
	/** Replaces the generated mount options (props plus one emitting handler per event). */
	options?: (props: Record<string, unknown>, emit: Emit) => O;
	/** The contract's `state` (for `useBindingState`); default `contract` when it declares one. */
	state?: ControllerContract<E, S>;
	/** The element the state follows; default the binding's `element` member. */
	element?: (binding: B) => E;
}

/** Lifecycle slots the contract maps, keyed by emit name (`dirtyChange`), minus event names. */
function lifecycleCallbacks(
	contract: Pick<AnyContract, 'events' | 'lifecycle'>,
): Record<string, string> {
	const callbacks: Record<string, string> = {};
	for (const slot of lifecycleOptionNames(contract)) {
		const name = lifecycleEmitName(slot);
		if (!(name in contract.events)) callbacks[name] = slot;
	}
	return callbacks;
}

/**
 * The emits a contract generates: every event, `update:<prop>` per model, the standard lifecycle
 * slots it maps (`dirtyChange`, `load`), then the callbacks.
 */
export function vueEmits(
	contract: Pick<AnyContract, 'events'>,
	callbacks: Readonly<Record<string, string>> = {},
): string[] {
	const models = Object.values(contract.events).flatMap((rule) =>
		rule.model ? [`update:${rule.model.prop}`] : [],
	);
	const names = [
		...Object.keys(contract.events),
		...models,
		...Object.keys(lifecycleCallbacks(contract)),
		...Object.keys(callbacks),
	];
	return [...new Set(names)];
}

/** Handler options that re-emit each event (and its model) from a Vue component. */
export function vueEmitters(
	contract: Pick<AnyContract, 'events'>,
	props: Record<string, unknown>,
	emit: Emit,
	callbacks: Readonly<Record<string, string>> = {},
): Record<string, (...args: unknown[]) => void> {
	const options: Record<string, (...args: unknown[]) => void> = {};
	for (const [name, rule] of Object.entries(contract.events)) {
		const model = rule.model;
		options[rule.option] = (...args) => {
			emit(name, ...args);
			if (!model) return;
			const value = model.value(...(args as never[]));
			if (value !== props[model.prop]) emit(`update:${model.prop}`, value);
		};
	}
	for (const [name, option] of Object.entries({ ...lifecycleCallbacks(contract), ...callbacks }))
		options[option] = (...args) => emit(name, ...args);
	return options;
}

export function defineVueBinding<
	PO extends ComponentObjectPropsOptions,
	H,
	O = Record<string, unknown>,
	B extends MountedBinding<O> = MountedBinding<O>,
	E = unknown,
	S = unknown,
>(config: VueBindingConfig<PO, O, B, H, E, S>) {
	const callbacks = config.callbacks ?? {};
	const keys = Object.keys(config.props);
	const stateContract = config.state ?? (config.contract as ControllerContract<E, S>);
	return defineComponent({
		name: config.name,
		props: config.props,
		emits: [...(config.emits ?? vueEmits(config.contract, callbacks))],
		setup(props, { emit, expose }) {
			const values = props as Record<string, unknown>;
			const host = ref<HTMLElement>();
			// Reactive, so state composables that read through the handle follow mount and unmount.
			const binding = shallowRef<B>();
			const controller = createBindingController<O, H, B, E, S>({
				handle: config.handle,
				mount: config.mount,
				contract: stateContract,
				onBinding: (value) => (binding.value = value),
				...(config.element ? { element: config.element } : {}),
			});
			const options = (): O =>
				config.options
					? config.options(values, emit as Emit)
					: ({
							...pickProps(config.contract, values),
							...vueEmitters(config.contract, values, emit as Emit, callbacks),
						} as O);
			onMounted(() => {
				controller.mount(host.value!, options());
			});
			watch(
				() => keys.map((key) => values[key]),
				() => controller.update(options()),
			);
			onBeforeUnmount(() => controller.destroy());
			const handle = deferredHandle(
				config.handle,
				() => binding.value as unknown as H | undefined,
				config.handleOptions ?? { lenientGetters: true },
			) as Record<string, unknown>;
			expose(attachState(handle, controller.state));
			return () => h('div', { ref: host });
		},
	});
}
