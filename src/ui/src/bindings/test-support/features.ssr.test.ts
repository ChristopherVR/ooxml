// @vitest-environment node
// The binding features render on a server: no DOM, no effects, the off state and the defaults.
import { createElement, createRef } from 'react';
import { renderToString } from 'react-dom/server';
import { createSSRApp, h, ref, ssrContextKey } from 'vue';
import { expect, it, vi } from 'vitest';
import { useEditorAssistant } from '../assistant/react';
import * as vueAssistant from '../assistant/vue';
import { useEditorCollaboration } from '../collaboration/react';
import * as vueCollaboration from '../collaboration/vue';
import { OfficeDefaultsProvider, useOfficeDefaults, withOfficeDefaults } from '../defaults/react';
import * as vueDefaults from '../defaults/vue';
import { createReactBinding } from '../react';
import { DEMO_CONTRACT, type DemoHandle, type DemoProps } from './demo-editor';

// The workspace test setup points Solid at its browser build; a server renders with this one.
vi.mock('solid-js', () => vi.importActual('../../../node_modules/solid-js/dist/server.js'));
vi.mock('solid-js/web', () => vi.importActual('../../../node_modules/solid-js/web/dist/server.js'));

it('has no DOM here', () => expect(typeof document).toBe('undefined'));

it('renders React on a server', () => {
	const mount = vi.fn();
	const Editor = withOfficeDefaults(
		createReactBinding<DemoProps, DemoHandle>({
			displayName: 'Editor',
			handle: DEMO_CONTRACT.handle,
			mount: mount as never,
		}),
	);
	function Status() {
		const ref = createRef<DemoHandle>();
		const { status } = useEditorCollaboration(ref);
		const { pending } = useEditorAssistant('docx', ref);
		return `${useOfficeDefaults().locale} ${status} ${pending.length}`;
	}
	const html = renderToString(
		createElement(
			OfficeDefaultsProvider,
			{ locale: 'de' },
			createElement(Editor, { className: 'page' }),
			createElement(Status),
		),
	);
	expect(html).toBe('<div class="page"></div>de off 0');
	expect(mount).not.toHaveBeenCalled();
});

it('sets Vue up on a server', () => {
	let seen: unknown;
	const Status = {
		setup() {
			const editor = ref();
			const { state } = vueCollaboration.useEditorCollaboration(editor);
			const assistant = vueAssistant.useEditorAssistant('docx', editor);
			const defaults = vueDefaults.useOfficeDefaults();
			seen = [defaults.value.locale, state.value.status, assistant.state.value.pending.length];
			return () => null;
		},
	};
	const Page = {
		setup() {
			vueDefaults.provideOfficeDefaults({ locale: 'de' });
			return () => h(Status);
		},
	};
	const app = createSSRApp(Page);
	app.provide(ssrContextKey, {});
	// Without a server renderer in this package, set up the two components the way it does.
	app.runWithContext(() => Page.setup());
	expect(h(Status).type).toBe(Status);
	app.runWithContext(() => Status.setup());
	expect(seen).toEqual([undefined, 'off', 0]);
});

it('renders Solid on a server', async () => {
	const { renderToString: renderSolid } = await import('solid-js/web');
	const { createComponent } = await import('solid-js');
	const defaults = await import('../defaults/solid');
	const { createEditorCollaboration } = await import('../collaboration/solid');
	const { createEditorAssistant } = await import('../assistant/solid');
	const { createSolidBinding } = await import('../solid');
	const mount = vi.fn();
	const Editor = defaults.withOfficeDefaults(
		createSolidBinding<{ class?: string }, object, object>({
			handle: {} as never,
			mount,
			options: () => ({}),
		}),
	);
	const html = renderSolid(() =>
		createComponent(defaults.OfficeDefaultsProvider, {
			locale: 'de',
			get children() {
				const { state } = createEditorCollaboration(() => undefined);
				const assistant = createEditorAssistant('docx', () => undefined);
				const text = `${defaults.useOfficeDefaults()().locale} ${state().status} ${assistant.state().pending.length}`;
				return [createComponent(Editor, { class: 'page' }), text];
			},
		}),
	);
	expect(html).toMatch(/^<div data-hk="[^"]*" class="page"><\/div>de off 0$/);
	expect(mount).not.toHaveBeenCalled();
});
