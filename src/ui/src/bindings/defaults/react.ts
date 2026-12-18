// `ooxml-ui/bindings/defaults/react`.
import {
	createContext,
	createElement,
	forwardRef,
	useContext,
	useState,
	type ComponentType,
	type Context,
	type ForwardRefExoticComponent,
	type PropsWithoutRef,
	type ReactElement,
	type ReactNode,
	type RefAttributes,
} from 'react';
import {
	createDefaultsMerger,
	NO_DEFAULTS,
	resolveDefaults,
	sharedContext,
	type DefaultRules,
	type OfficeDefaults,
} from './defaults';

/** Made on first use, so importing this module on a server creates nothing. */
const context = (): Context<OfficeDefaults> =>
	sharedContext(createContext, () => createContext(NO_DEFAULTS));

export interface OfficeDefaultsProviderProps extends OfficeDefaults {
	children?: ReactNode;
}

/**
 * Theme, colours and locale for every Office component below, whatever its product. A nested
 * provider inherits what it leaves out. An explicit prop on a component wins.
 */
export function OfficeDefaultsProvider(props: OfficeDefaultsProviderProps): ReactElement {
	const { theme, themeColors, locale, children } = props;
	const [merge] = useState(createDefaultsMerger);
	const value = merge(useContext(context()), { theme, themeColors, locale });
	return createElement(context().Provider, { value }, children);
}

/** The defaults in effect here; an empty object without a provider. */
export function useOfficeDefaults(): OfficeDefaults {
	return useContext(context());
}

/** `component` taking the provider's value for each prop in `rules` its host leaves undefined. */
export function withOfficeDefaults<Props extends object, H>(
	component: ForwardRefExoticComponent<PropsWithoutRef<Props> & RefAttributes<H>>,
	rules?: DefaultRules,
): ForwardRefExoticComponent<PropsWithoutRef<Props> & RefAttributes<H>> {
	const wrapped = forwardRef<H, Props>(function WithOfficeDefaults(props, ref) {
		const resolved = resolveDefaults<object>(props, useOfficeDefaults(), rules);
		return createElement(
			component as unknown as ComponentType<object>,
			{ ...resolved, ref } as object,
		);
	});
	wrapped.displayName = component.displayName;
	return wrapped;
}
