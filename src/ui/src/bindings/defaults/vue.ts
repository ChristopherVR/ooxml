// `ooxml-ui/bindings/defaults/vue`.
import {
	computed,
	defineComponent,
	inject,
	provide,
	toValue,
	type ComputedRef,
	type InjectionKey,
	type MaybeRefOrGetter,
	type PropType,
} from 'vue';
import {
	createDefaultsMerger,
	liveDefaults,
	NO_DEFAULTS,
	OFFICE_DEFAULTS_KEY,
	type DefaultRules,
	type OfficeDefaults,
	type OfficeThemeColors,
} from './defaults';

const KEY = OFFICE_DEFAULTS_KEY as InjectionKey<ComputedRef<OfficeDefaults>>;
const none = () => computed(() => NO_DEFAULTS);

/**
 * Composable: theme, colours and locale for every Office component below the calling one. Pass a
 * ref or getter to change them live. What it leaves out comes from an outer provider.
 */
export function provideOfficeDefaults(defaults: MaybeRefOrGetter<OfficeDefaults>): void {
	const outer = inject(KEY, none, true);
	const merge = createDefaultsMerger();
	provide(
		KEY,
		computed(() => merge(outer.value, toValue(defaults))),
	);
}

/** Composable: the defaults in effect here; an empty object without a provider. */
export function useOfficeDefaults(): ComputedRef<OfficeDefaults> {
	return inject(KEY, none, true);
}

/** `provideOfficeDefaults` as a component with a default slot and no element of its own. */
export const OfficeDefaultsProvider = defineComponent({
	name: 'OfficeDefaultsProvider',
	props: {
		theme: String as PropType<OfficeDefaults['theme']>,
		themeColors: Object as PropType<OfficeThemeColors>,
		locale: String,
	},
	setup(props, { slots }) {
		provideOfficeDefaults(() => ({
			theme: props.theme,
			themeColors: props.themeColors,
			locale: props.locale,
		}));
		return () => slots.default?.();
	},
});

type Setup = (props: object, context: unknown) => unknown;

/**
 * `component` (a `defineVueBinding` result) taking the provider's value for each prop in `rules`
 * its host leaves out. The component stays one component: its template ref, emits and `v-model`
 * are unchanged.
 */
export function withOfficeDefaults<C extends object>(component: C, rules?: DefaultRules): C {
	const { setup } = component as { setup?: Setup };
	if (!setup) throw new TypeError('withOfficeDefaults needs a component with setup().');
	const withDefaults: Setup = (props, context) => {
		const defaults = inject(KEY, undefined);
		return setup(defaults ? liveDefaults(props, () => defaults.value, rules) : props, context);
	};
	return { ...component, setup: withDefaults };
}
