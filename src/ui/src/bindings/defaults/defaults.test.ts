import { describe, expect, it } from 'vitest';
import { FakeInjector, fakeAngular, signal } from '../test-support/fake-angular';
import { sharedContext } from './defaults';
import {
	angularDefaults,
	createDefaultsMerger,
	liveDefaults,
	mergeDefaults,
	NO_DEFAULTS,
	resolveDefaults,
	svelteDefaults,
	type DefaultRules,
	type OfficeDefaults,
} from './index';

describe('merging and precedence', () => {
	it('inherits what a nested provider leaves out, colour by colour', () => {
		const outer: OfficeDefaults = {
			theme: 'dark',
			locale: 'de',
			themeColors: { primary: 'red', card: 'white' },
		};
		expect(
			mergeDefaults(outer, {
				theme: undefined,
				locale: 'fr',
				themeColors: { primary: 'blue', card: undefined },
			}),
		).toEqual({ theme: 'dark', locale: 'fr', themeColors: { primary: 'blue', card: 'white' } });
		expect(mergeDefaults(outer, {}).themeColors).toBe(outer.themeColors);
	});

	it('keeps the merged object while nothing changed by value', () => {
		const merge = createDefaultsMerger();
		const first = merge(NO_DEFAULTS, { themeColors: { primary: 'red' } });
		expect(merge(NO_DEFAULTS, { themeColors: { primary: 'red' } })).toBe(first);
		expect(merge(NO_DEFAULTS, { themeColors: { primary: 'blue' } })).not.toBe(first);
	});

	it('fills only the props the host left undefined, and nothing without a provider', () => {
		const props = { theme: 'light', locale: undefined, zoom: 2 };
		expect(resolveDefaults(props, NO_DEFAULTS)).toBe(props);
		expect(resolveDefaults(props, { theme: 'dark', locale: 'de' })).toEqual({
			theme: 'light',
			locale: 'de',
			zoom: 2,
			themeColors: {},
		});
		// A default that is gone resets the editor.
		expect(resolveDefaults({}, {})).toEqual({ theme: 'auto', locale: 'en', themeColors: {} });
	});

	it('maps values to a product, the same object for the same source', () => {
		const rules: DefaultRules = {
			themeColors: { from: 'themeColors', map: (colors) => ({ accent: colors.primary }) },
			label: { from: 'locale', map: (locale: string) => locale.toUpperCase() },
		};
		const defaults: OfficeDefaults = { locale: 'de', themeColors: { primary: 'red' } };
		const first = resolveDefaults<Record<string, unknown>>({}, defaults, rules);
		expect(first).toEqual({ themeColors: { accent: 'red' }, label: 'DE' });
		expect(resolveDefaults<Record<string, unknown>>({}, defaults, rules)['themeColors']).toBe(
			first['themeColors'],
		);
		const live = liveDefaults<Record<string, unknown>>({ label: 'x' }, () => defaults, rules);
		expect([live['label'], live['themeColors'], live['other']]).toEqual([
			'x',
			{ accent: 'red' },
			undefined,
		]);
	});

	it('gives every copy of the package one context per framework copy', () => {
		const owner = () => {};
		const made = sharedContext(owner, () => ({}));
		expect(sharedContext(owner, () => ({}))).toBe(made);
		expect(
			sharedContext(
				() => {},
				() => ({}),
			),
		).not.toBe(made);
	});
});

describe('Angular', () => {
	it('provides, nests, follows signals and is empty without a provider', () => {
		// Two products, each calling the helper: one token.
		const word = angularDefaults(fakeAngular as never);
		const excel = angularDefaults(fakeAngular as never);
		const theme = signal<'light' | 'dark'>('light');
		const page = new FakeInjector([
			word.provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' })),
		]);
		const section = new FakeInjector([excel.provideOfficeDefaults({ locale: 'fr' })], page);
		const below = new FakeInjector([], section).run(() => excel.injectOfficeDefaults());
		expect(below()).toEqual({ theme: 'light', locale: 'fr' });
		expect(below()).toBe(below());
		theme.set('dark');
		expect(below().theme).toBe('dark');
		expect(page.run(() => word.injectOfficeDefaults())()).toEqual({ theme: 'dark', locale: 'de' });
		expect(new FakeInjector().run(() => word.injectOfficeDefaults())()).toBe(NO_DEFAULTS);
	});
});

describe('Svelte', () => {
	it('keeps a getter in the context, nested over the outer one', () => {
		let contexts = new Map<unknown, unknown>();
		const svelte = {
			getContext: <T>(key: unknown) => contexts.get(key) as T,
			setContext: <T>(key: unknown, value: T) => {
				contexts = new Map(contexts).set(key, value);
				return value;
			},
		};
		const defaults = svelteDefaults(svelte);
		expect(defaults.getOfficeDefaults()()).toBe(NO_DEFAULTS);
		let locale = 'de';
		defaults.setOfficeDefaults(() => ({ theme: 'dark', locale }));
		svelteDefaults(svelte).setOfficeDefaults({ themeColors: { primary: 'red' } });
		const read = defaults.getOfficeDefaults();
		expect(read()).toEqual({ theme: 'dark', locale: 'de', themeColors: { primary: 'red' } });
		locale = 'es';
		expect(read().locale).toBe('es');
	});
});
