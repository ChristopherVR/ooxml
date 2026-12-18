// `ooxml-ui/bindings/defaults/solid`.
import {
	createComponent,
	createContext,
	createMemo,
	mergeProps,
	useContext,
	type Accessor,
	type Context,
	type JSX,
} from 'solid-js';
import {
	createDefaultsMerger,
	liveDefaults,
	NO_DEFAULTS,
	OFFICE_DEFAULT_RULES,
	sharedContext,
	type DefaultRules,
	type OfficeDefaults,
} from './defaults';

const none: Accessor<OfficeDefaults> = () => NO_DEFAULTS;
const context = (): Context<Accessor<OfficeDefaults> | undefined> =>
	sharedContext(createContext, () => createContext<Accessor<OfficeDefaults>>());

export interface OfficeDefaultsProviderProps extends OfficeDefaults {
	children?: JSX.Element;
}

/**
 * Theme, colours and locale for every Office component below, whatever its product. A nested
 * provider inherits what it leaves out. An explicit prop on a component wins.
 */
export function OfficeDefaultsProvider(props: OfficeDefaultsProviderProps): JSX.Element {
	const outer = useOfficeDefaults();
	const merge = createDefaultsMerger();
	const value = createMemo(() =>
		merge(outer(), {
			theme: props.theme,
			themeColors: props.themeColors,
			locale: props.locale,
		}),
	);
	return createComponent(context().Provider, {
		value,
		get children() {
			return props.children;
		},
	});
}

/** The defaults in effect here, as an accessor; an empty object without a provider. */
export function useOfficeDefaults(): Accessor<OfficeDefaults> {
	return useContext(context()) ?? none;
}

/** `component` taking the provider's value for each prop in `rules` its host leaves undefined. */
export function withOfficeDefaults<Props extends object, R>(
	component: (props: Props) => R,
	rules: DefaultRules = OFFICE_DEFAULT_RULES,
): (props: Props) => R {
	return (props) => {
		const defaults = useContext(context());
		if (!defaults) return component(props);
		// Own getters rather than a bare proxy: a component may pass its props through `mergeProps` or
		// `splitProps`, which look at the properties a props object has.
		const live = liveDefaults(props, defaults, rules) as Record<string, unknown>;
		const filled = Object.defineProperties(
			{},
			Object.fromEntries(
				Object.keys(rules).map((name) => [name, { enumerable: true, get: () => live[name] }]),
			),
		);
		return component(mergeProps(props, filled) as Props);
	};
}
