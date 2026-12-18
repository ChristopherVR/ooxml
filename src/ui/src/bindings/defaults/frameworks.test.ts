// @vitest-environment jsdom
import { StrictMode, act, createElement, createRef, type ReactNode } from 'react';
import { createRoot } from 'react-dom/client';
import { createComponent, createSignal, mergeProps, splitProps } from 'solid-js';
import { render } from 'solid-js/web';
import { createApp, h, nextTick, reactive, ref } from 'vue';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { createReactBinding } from '../react';
import { createSolidBinding } from '../solid';
import {
	DEMO_CONTRACT,
	mountDemo,
	shownEditors,
	type DemoBinding,
	type DemoHandle,
	type DemoProps,
} from '../test-support/demo-editor';
import { defineVueBinding } from '../vue';
import * as react from './react';
import * as solid from './solid';
import * as vue from './vue';

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
beforeEach(() => void (reactAct.IS_REACT_ACT_ENVIRONMENT = true));
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});
const newHost = () => document.body.appendChild(document.createElement('div'));
const shown = () =>
	shownEditors().map(({ theme, locale, themeColors }) => ({ theme, locale, themeColors }));

describe('React', () => {
	// Two products built apart, under one provider.
	const product = (displayName: string) =>
		react.withOfficeDefaults(
			createReactBinding<DemoProps, DemoHandle, DemoProps, DemoBinding>({
				displayName,
				handle: DEMO_CONTRACT.handle,
				mount: mountDemo,
				contract: DEMO_CONTRACT,
			}),
		);
	const Word = product('Word');
	const Excel = product('Excel');

	it('supplies every product below, lets a prop win and changes live without a remount', () => {
		const handle = createRef<DemoHandle>();
		const root = createRoot(newHost());
		const page = (theme: 'light' | 'dark', locale: string | undefined) =>
			createElement(
				StrictMode,
				null,
				createElement(
					react.OfficeDefaultsProvider,
					{ theme, locale, themeColors: { primary: 'red' } },
					createElement(Word, { ref: handle }),
					createElement(
						react.OfficeDefaultsProvider,
						{ themeColors: { card: 'white' } },
						createElement(Excel, { theme: 'auto' }),
					),
				) as ReactNode,
			);
		act(() => root.render(page('light', 'de')));
		expect(Word.displayName).toBe('Word');
		expect(shown()).toEqual([
			{ theme: 'light', locale: 'de', themeColors: { primary: 'red' } },
			{ theme: 'auto', locale: 'de', themeColors: { primary: 'red', card: 'white' } },
		]);
		const before = shownEditors();
		expect(handle.current!.element).toBe(before[0]);
		act(() => root.render(page('dark', undefined)));
		expect(shownEditors()).toEqual(before);
		expect(shown().map(({ theme, locale }) => [theme, locale])).toEqual([
			['dark', 'en'],
			['auto', 'en'],
		]);
		act(() => root.unmount());
	});

	it('works without a provider as the bare component does', () => {
		let seen: unknown;
		const Probe = () => ((seen = react.useOfficeDefaults()), null);
		const root = createRoot(newHost());
		act(() =>
			root.render([
				createElement(Word, { key: 1, locale: 'fr' }),
				createElement(Probe, { key: 2 }),
			]),
		);
		expect(shown()).toEqual([{ theme: 'auto', locale: 'fr', themeColors: undefined }]);
		expect(seen).toEqual({});
		act(() => root.unmount());
	});
});

describe('Vue', () => {
	const Word = vue.withOfficeDefaults(
		defineVueBinding({
			name: 'Word',
			props: { theme: String, themeColors: Object, locale: String, collaboration: Object },
			contract: DEMO_CONTRACT,
			handle: DEMO_CONTRACT.handle,
			mount: mountDemo as never,
		}),
	);

	it('supplies below, lets a prop win, changes live and keeps the template ref', async () => {
		const editor = ref<DemoHandle>();
		const defaults = reactive<{ theme: 'light' | 'dark'; locale?: string }>({
			theme: 'light',
			locale: 'de',
		});
		let seen!: ReturnType<typeof vue.useOfficeDefaults>;
		const Probe = {
			setup() {
				seen = vue.useOfficeDefaults();
				return () => null;
			},
		};
		const app = createApp({
			setup: () => () =>
				h(vue.OfficeDefaultsProvider, { ...defaults }, () => [
					h(Word, { ref: editor }),
					h(vue.OfficeDefaultsProvider, { themeColors: { primary: 'red' } }, () => [
						h(Word, { theme: 'auto' }),
						h(Probe),
					]),
				]),
		});
		app.mount(newHost());
		await nextTick();
		expect(shown()).toEqual([
			{ theme: 'light', locale: 'de', themeColors: {} },
			{ theme: 'auto', locale: 'de', themeColors: { primary: 'red' } },
		]);
		const before = shownEditors();
		expect(editor.value!.element).toBe(before[0]);
		defaults.theme = 'dark';
		delete defaults.locale;
		await nextTick();
		expect(shownEditors()).toEqual(before);
		expect(shown().map(({ theme, locale }) => [theme, locale])).toEqual([
			['dark', 'en'],
			['auto', 'en'],
		]);
		expect(seen.value).toEqual({ theme: 'dark', themeColors: { primary: 'red' } });
		app.unmount();
	});

	it('works without a provider as the bare component does', async () => {
		const app = createApp(() => h(Word, { locale: 'fr' }));
		app.mount(newHost());
		await nextTick();
		expect(shown()).toEqual([{ theme: 'auto', locale: 'fr', themeColors: undefined }]);
		app.unmount();
	});
});

describe('Solid', () => {
	const Word = solid.withOfficeDefaults(
		createSolidBinding<DemoProps & { class?: string }, DemoHandle, DemoProps, DemoBinding>({
			handle: DEMO_CONTRACT.handle,
			mount: mountDemo,
			contract: DEMO_CONTRACT,
			options: (props) => ({
				theme: props.theme,
				locale: props.locale,
				themeColors: props.themeColors,
			}),
		}),
	);

	it('supplies below, lets a prop win and changes live without a remount', () => {
		const [theme, setTheme] = createSignal<'light' | 'dark'>('light');
		const [locale, setLocale] = createSignal<string | undefined>('de');
		let seen!: () => unknown;
		const dispose = render(
			() =>
				createComponent(solid.OfficeDefaultsProvider, {
					get theme() {
						return theme();
					},
					get locale() {
						return locale();
					},
					get children() {
						return [
							createComponent(Word, {}),
							createComponent(solid.OfficeDefaultsProvider, {
								themeColors: { primary: 'red' },
								get children() {
									seen = solid.useOfficeDefaults();
									return createComponent(Word, { theme: 'auto' });
								},
							}),
						];
					},
				}),
			newHost(),
		);
		expect(shown()).toEqual([
			{ theme: 'light', locale: 'de', themeColors: {} },
			{ theme: 'auto', locale: 'de', themeColors: { primary: 'red' } },
		]);
		const before = shownEditors();
		setTheme('dark');
		setLocale(undefined);
		expect(shownEditors()).toEqual(before);
		expect(shown().map((entry) => [entry.theme, entry.locale])).toEqual([
			['dark', 'en'],
			['auto', 'en'],
		]);
		expect(seen()).toEqual({ theme: 'dark', themeColors: { primary: 'red' } });
		dispose();
	});

	it('survives a component that merges or splits its props', () => {
		const [theme, setTheme] = createSignal<'light' | 'dark'>('light');
		let merged!: DemoProps;
		let split!: DemoProps;
		const Probe = solid.withOfficeDefaults((props: DemoProps) => {
			merged = mergeProps(props, { className: 'x' });
			split = splitProps(props, ['theme', 'locale'])[0];
			return null;
		});
		const dispose = render(
			() =>
				createComponent(solid.OfficeDefaultsProvider, {
					get theme() {
						return theme();
					},
					get children() {
						return createComponent(Probe, { locale: 'fr' }) as never;
					},
				}),
			newHost(),
		);
		expect([merged.theme, merged.locale, split.theme, split.locale]).toEqual([
			'light',
			'fr',
			'light',
			'fr',
		]);
		setTheme('dark');
		expect([merged.theme, split.theme]).toEqual(['dark', 'dark']);
		dispose();
	});

	it('works without a provider as the bare component does', () => {
		const dispose = render(() => createComponent(Word, { locale: 'fr' }), newHost());
		expect(shown()).toEqual([{ theme: 'auto', locale: 'fr', themeColors: undefined }]);
		dispose();
	});
});
