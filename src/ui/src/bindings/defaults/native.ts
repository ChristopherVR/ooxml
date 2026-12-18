// The Angular and Svelte halves of the defaults. This package imports neither framework, so a
// product passes in the functions of its own copy; the token and the context key are shared.
import {
	createDefaultsMerger,
	NO_DEFAULTS,
	OFFICE_DEFAULTS_KEY,
	sharedContext,
	type OfficeDefaults,
} from './defaults';

/** Defaults, or a function (a signal, a getter over `$state`) read again whenever it changes. */
export type DefaultsSource = OfficeDefaults | (() => OfficeDefaults);
const reader = (source: DefaultsSource): (() => OfficeDefaults) =>
	typeof source === 'function' ? source : () => source;
const none = (): OfficeDefaults => NO_DEFAULTS;

/** The parts of `@angular/core` that `angularDefaults` uses. */
export interface AngularDefaultsCore {
	// oxlint-disable-next-line typescript/no-explicit-any -- Angular's own token and overload types.
	InjectionToken: new (description: string) => any;
	// oxlint-disable-next-line typescript/no-explicit-any -- as above.
	inject(token: any, options?: any): any;
	computed<T>(read: () => T): () => T;
}

/** An Angular `FactoryProvider`. */
export interface OfficeDefaultsFactoryProvider {
	// oxlint-disable-next-line typescript/no-explicit-any -- how Angular types a provider's token.
	provide: any;
	useFactory: () => () => OfficeDefaults;
}

export interface AngularDefaults {
	/** For `bootstrapApplication`, a route or a component's `providers`. Nested ones merge. */
	provideOfficeDefaults(source: DefaultsSource): OfficeDefaultsFactoryProvider;
	/** The defaults here as a signal; empty without a provider. Needs an injection context. */
	injectOfficeDefaults(): () => OfficeDefaults;
}

/** `angularDefaults({ InjectionToken, inject, computed })`: every product gets the same token. */
export function angularDefaults(angular: AngularDefaultsCore): AngularDefaults {
	const { InjectionToken, inject, computed } = angular;
	const token: unknown = sharedContext(
		InjectionToken,
		() => new InjectionToken('ooxml-ui.office-defaults'),
	);
	return {
		provideOfficeDefaults: (source) => ({
			provide: token,
			useFactory: () => {
				const outer = (inject(token, { optional: true, skipSelf: true }) ?? none) as typeof none;
				const merge = createDefaultsMerger();
				const own = reader(source);
				return computed(() => merge(outer(), own()));
			},
		}),
		injectOfficeDefaults: () => (inject(token, { optional: true }) ?? none) as typeof none,
	};
}

/** Svelte's `getContext` and `setContext`. */
export interface SvelteContexts {
	getContext<T>(key: unknown): T;
	setContext<T>(key: unknown, value: T): T;
}

export interface SvelteDefaults {
	/** Call while a component initialises; pass a getter to follow `$state` and props. */
	setOfficeDefaults(source: DefaultsSource): void;
	/** A getter for the defaults here: read it in markup, `$derived` or an effect. */
	getOfficeDefaults(): () => OfficeDefaults;
}

/** `svelteDefaults({ getContext, setContext })`. */
export function svelteDefaults({ getContext, setContext }: SvelteContexts): SvelteDefaults {
	const current = () => getContext<typeof none | undefined>(OFFICE_DEFAULTS_KEY) ?? none;
	return {
		setOfficeDefaults(source) {
			const outer = current();
			const merge = createDefaultsMerger();
			const own = reader(source);
			setContext(OFFICE_DEFAULTS_KEY, () => merge(outer(), own()));
		},
		getOfficeDefaults: current,
	};
}
