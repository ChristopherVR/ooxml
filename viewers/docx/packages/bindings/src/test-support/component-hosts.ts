// The component frameworks' hosts (see `feature-host.ts`).
import { createElement, StrictMode, useRef } from 'react';
import { flushSync } from 'react-dom';
import { createRoot } from 'react-dom/client';
import {
	createComponent,
	createMemo,
	createRenderEffect,
	createRoot as createSolidRoot,
	createSignal,
} from 'solid-js';
import { flushSync as flushSvelte, mount, unmount } from 'svelte';
import { createApp, h, nextTick, ref, shallowRef } from 'vue';
import type { EditorHandle } from '../index';
import * as react from '../react';
import * as solid from '../solid';
import * as vue from '../vue';
import type { FeatureHost, HostProps, MountHost } from './feature-host';
import SvelteHost from './FeatureHost.svelte';

/** Under StrictMode, so every effect is also torn down and run again. */
export const reactHost: MountHost = (node, initial) => {
	let props = initial;
	let collaboration!: ReturnType<typeof react.useWordCollaboration>;
	let assistant!: ReturnType<typeof react.useWordAssistant>;
	let defaults!: ReturnType<typeof react.useOfficeDefaults>;
	function App({ show, defaults: _provider, assistant: options, ...editorProps }: HostProps) {
		const editor = useRef<EditorHandle>(null);
		collaboration = react.useWordCollaboration(editor);
		assistant = react.useWordAssistant(editor, options);
		defaults = react.useOfficeDefaults();
		return show ? createElement(react.WordEditor, { ...editorProps, ref: editor }) : null;
	}
	const root = createRoot(node);
	const draw = () => {
		const app = createElement(App, props);
		const page = props.defaults
			? createElement(react.OfficeDefaultsProvider, props.defaults, app)
			: app;
		flushSync(() => root.render(createElement(StrictMode, null, page)));
	};
	draw();
	return {
		collaboration: () => collaboration,
		sharing: collaboration,
		assistant: () => assistant,
		tools: assistant,
		defaults: () => defaults,
		set(patch) {
			props = { ...props, ...patch };
			draw();
		},
		destroy: () => flushSync(() => root.unmount()),
	};
};

export const vueHost: MountHost = async (node, initial) => {
	const props = shallowRef(initial);
	let host!: Omit<FeatureHost, 'set' | 'destroy'>;
	const App = {
		setup() {
			const editor = ref<EditorHandle>();
			const sharing = vue.useWordCollaboration(editor);
			const tools = vue.useWordAssistant(editor, () => props.value.assistant ?? {});
			const defaults = vue.useOfficeDefaults();
			host = {
				collaboration: () => sharing.state.value,
				sharing,
				assistant: () => tools.state.value,
				tools,
				defaults: () => defaults.value,
			};
			return () => {
				const { show, defaults: _provider, assistant: _options, ...rest } = props.value;
				return show ? h(vue.WordEditor, { ...rest, ref: editor } as never) : null;
			};
		},
	};
	const app = createApp(() =>
		props.value.defaults
			? h(vue.OfficeDefaultsProvider, { ...props.value.defaults } as never, () => h(App))
			: h(App),
	);
	app.mount(node);
	await nextTick();
	return {
		...host,
		async set(patch) {
			props.value = { ...props.value, ...patch };
			await nextTick();
		},
		destroy: () => app.unmount(),
	};
};

export const solidHost: MountHost = (node, initial) => {
	const [props, setProps] = createSignal(initial);
	let host!: Omit<FeatureHost, 'set' | 'destroy'>;
	const App = () => {
		const [editor, setEditor] = createSignal<EditorHandle>();
		const sharing = solid.createWordCollaboration(editor);
		const tools = solid.createWordAssistant(editor, () => props().assistant ?? {});
		host = {
			collaboration: sharing.state,
			sharing,
			assistant: tools.state,
			tools,
			defaults: solid.useOfficeDefaults(),
		};
		const show = createMemo(() => props().show);
		const child = createMemo(() =>
			show()
				? createComponent(solid.WordEditor, {
						editorRef: (handle) => setEditor(() => handle),
						get theme() {
							return props().theme;
						},
						get locale() {
							return props().locale;
						},
						get clockDefaults() {
							return props().clockDefaults;
						},
						get documentModel() {
							return props().documentModel;
						},
						get collaboration() {
							return props().collaboration;
						},
					})
				: document.createComment('hidden'),
		);
		// Placed by hand: in this setup `solid-js/web` inserts with Solid's server build, which never
		// updates what it inserted.
		createRenderEffect(() => node.replaceChildren(child() as Node));
		return undefined;
	};
	const dispose = createSolidRoot((end) => {
		if (!initial.defaults) createComponent(App, {});
		else
			createComponent(solid.OfficeDefaultsProvider, {
				get theme() {
					return props().defaults?.theme;
				},
				get themeColors() {
					return props().defaults?.themeColors;
				},
				get locale() {
					return props().defaults?.locale;
				},
				get children() {
					return createComponent(App, {});
				},
			});
		return end;
	});
	return {
		...host,
		set: (patch) => void setProps((current) => ({ ...current, ...patch })),
		destroy: dispose,
	};
};

export const svelteHost: MountHost = (node, initial) => {
	let host!: Omit<FeatureHost, 'destroy'>;
	const component = mount(SvelteHost, {
		target: node,
		props: { initial, ready: (value: typeof host) => (host = value) },
	});
	flushSvelte();
	return {
		...host,
		set(patch) {
			void host.set(patch);
			flushSvelte();
		},
		destroy: () => void unmount(component),
	};
};
