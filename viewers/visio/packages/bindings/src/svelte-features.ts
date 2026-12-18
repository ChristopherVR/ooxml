// What the Svelte package's main entry adds for the binding features; the hooks are in `/runes`.
import { getContext, setContext } from 'svelte';
import {
	svelteDefaults,
	type DefaultsSource,
	type OfficeDefaults,
} from 'ooxml-ui/bindings/defaults';

const defaults = svelteDefaults({ getContext, setContext });

/**
 * Theme, colours and locale for every Office component below the calling one (Word, Excel and
 * Visio alike). Call it while a layout component initialises; pass a getter over `$state` to change
 * them live. A nested call inherits what it leaves out, and a prop set on a component wins.
 *
 * ```svelte
 * setOfficeDefaults(() => ({ theme, locale }));
 * ```
 */
export const setOfficeDefaults = (source: DefaultsSource): void =>
	defaults.setOfficeDefaults(source);

/** A getter for the defaults in effect here, empty without `setOfficeDefaults` above. Read it in markup, `$derived` or an effect. */
export const getOfficeDefaults = (): (() => OfficeDefaults) => defaults.getOfficeDefaults();

export * from './features';
