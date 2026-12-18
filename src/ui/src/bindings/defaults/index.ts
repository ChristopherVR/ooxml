// `ooxml-ui/bindings/defaults`: one provider of theme, colours and locale for every product on a
// page, framework-neutral. The providers are the `/react`, `/vue` and `/solid` subpaths; Angular
// products use `angularDefaults`, Svelte products `svelteDefaults`.
export {
	createDefaultsMerger,
	liveDefaults,
	mergeDefaults,
	NO_DEFAULTS,
	OFFICE_DEFAULT_RULES,
	resolveDefaults,
	type DefaultRule,
	type DefaultRules,
	type OfficeDefaults,
	type OfficeThemeColors,
} from './defaults';
export {
	angularDefaults,
	svelteDefaults,
	type AngularDefaults,
	type AngularDefaultsCore,
	type DefaultsSource,
	type OfficeDefaultsFactoryProvider,
	type SvelteContexts,
	type SvelteDefaults,
} from './native';
