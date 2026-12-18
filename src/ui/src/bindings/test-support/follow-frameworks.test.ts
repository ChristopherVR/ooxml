// @vitest-environment jsdom
// The collaboration and assistant hooks of every framework, over editors mounted by the factories:
// StrictMode, unmount and remount, the prop against `join`, and pending edits.
import { StrictMode, act, createElement, useEffect, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import {
	createMemo,
	createRenderEffect,
	createRoot as createSolidRoot,
	createSignal,
} from 'solid-js';
import { createApp, effectScope, h, nextTick, reactive, ref } from 'vue';
import { normalizeAiPolicy } from 'ooxml-core/ai';
import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest';
import * as neutralAssistant from '../assistant/index';
import * as reactAssistant from '../assistant/react';
import * as solidAssistant from '../assistant/solid';
import * as vueAssistant from '../assistant/vue';
import { injectEditorCollaboration } from '../collaboration/index';
import * as reactCollaboration from '../collaboration/react';
import * as solidCollaboration from '../collaboration/solid';
import * as vueCollaboration from '../collaboration/vue';
import { createReactBinding } from '../react';
import { createSolidBinding } from '../solid';
import { defineVueBinding } from '../vue';
import {
	DEMO_CONTRACT,
	demoEditor,
	mountDemo,
	shownEditors,
	type DemoBinding,
	type DemoHandle,
	type DemoProps,
} from './demo-editor';
import { DestroyRef, FakeInjector, fakeAngular, signal } from './fake-angular';

type Collaboration = ReturnType<typeof reactCollaboration.useEditorCollaboration>;
type Assistant = ReturnType<typeof reactAssistant.useEditorAssistant>;

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
beforeEach(() => void (reactAct.IS_REACT_ACT_ENVIRONMENT = true));
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});
const newHost = () => document.body.appendChild(document.createElement('div'));
const ROOM: CollaborationOptions = { roomId: 'plan' };
const PROP: CollaborationOptions = { roomId: 'from-prop' };

/** One edit tool, so these tests load no document engine. */
const editTool = {
	name: 'demo_append',
	description: 'Appends a byte',
	version: 1,
	format: 'xlsx',
	extensions: [],
	input: {},
	fileInput: {},
	jsonSchema: () => ({}),
	kind: 'edit',
	run: async (bytes: Uint8Array) => ({ bytes: new Uint8Array([...bytes, 1]) }),
} as const;
const tools = async () => [editTool];
const append = (assistant: Pick<Assistant, 'call'>) =>
	assistant.call('demo_append', { target: 'xlsx' });
const flush = () => new Promise((resolve) => setTimeout(resolve, 0));

describe('React', () => {
	const Editor = createReactBinding<DemoProps, DemoHandle, DemoProps, DemoBinding>({
		displayName: 'Editor',
		handle: DEMO_CONTRACT.handle,
		mount: mountDemo,
		contract: DEMO_CONTRACT,
	});

	it('joins through StrictMode, rejoins a remounted editor and yields to the prop', () => {
		let collaboration!: Collaboration;
		function App({ show = true, prop }: { show?: boolean; prop?: CollaborationOptions }) {
			const editor = useRef<DemoHandle>(null);
			collaboration = reactCollaboration.useEditorCollaboration(editor);
			const { join } = collaboration;
			useEffect(() => void join(ROOM), [join]);
			return show ? createElement(Editor, { ref: editor, collaboration: prop }) : null;
		}
		const root = createRoot(newHost());
		const draw = (props: Parameters<typeof App>[0]) =>
			act(() => root.render(createElement(StrictMode, null, createElement(App, props))));
		draw({});
		expect(collaboration).toMatchObject({ mounted: true, joining: true, owner: 'join' });
		act(() => shownEditors()[0]!.openRoom());
		expect(collaboration).toMatchObject({ active: true, peers: [{ name: 'Grace' }] });
		draw({ show: false });
		expect(collaboration).toMatchObject({ mounted: false, active: false });
		draw({});
		expect(shownEditors()[0]!.collaboration).toBe(ROOM);
		act(() => shownEditors()[0]!.openRoom());
		draw({ prop: PROP });
		act(() => shownEditors()[0]!.openRoom());
		expect(collaboration).toMatchObject({ owner: 'prop', roomId: 'from-prop' });
		expect(collaboration.leave()).toBe(false);
		const last = shownEditors()[0]!;
		act(() => root.unmount());
		// Detached: a late change of the gone editor reaches nobody.
		const seen = collaboration;
		act(() => last.announce());
		expect(collaboration).toBe(seen);
	});

	it('holds edits until approved, and rejects them on unmount', async () => {
		let assistant!: Assistant;
		function App({ mode }: { mode?: 'read-only' }) {
			const editor = useRef<DemoHandle>(null);
			assistant = reactAssistant.useEditorAssistant('xlsx', editor, { tools, mode });
			return createElement(Editor, { ref: editor });
		}
		const root = createRoot(newHost());
		const draw = (props: Parameters<typeof App>[0]) =>
			act(() => root.render(createElement(StrictMode, null, createElement(App, props))));
		draw({});
		expect(assistant.targets).toEqual([{ id: 'xlsx', format: 'xlsx' }]);
		let edit!: ReturnType<typeof append>;
		await act(async () => {
			edit = append(assistant);
			await flush();
		});
		await act(() => vi.waitFor(() => expect(assistant.pending).toHaveLength(1)));
		act(() => void assistant.approve(assistant.pending[0]!.id));
		expect(assistant.pending).toEqual([]);
		expect((await edit).changed).toBe(true);
		expect(shownEditors()[0]!.bytes).toHaveLength(1);
		await act(async () => {
			edit = append(assistant);
			await flush();
		});
		await act(() => vi.waitFor(() => expect(assistant.pending).toHaveLength(1)));
		act(() => root.unmount());
		expect((await edit).changed).toBe(false);
	});

	it('follows options and a shared bridge', () => {
		const bridge = neutralAssistant.createAssistantBridge();
		let assistant!: Assistant;
		let shared!: ReturnType<typeof reactAssistant.useAssistantBridge>;
		function App(options: neutralAssistant.EditorAssistantOptions) {
			const editor = useRef<DemoHandle>(null);
			assistant = reactAssistant.useEditorAssistant('xlsx', editor, options);
			shared = reactAssistant.useAssistantBridge(bridge);
			return createElement(Editor, { ref: editor });
		}
		const root = createRoot(newHost());
		act(() => root.render(createElement(App, { mode: 'read-only' })));
		expect(assistant.mode).toBe('read-only');
		act(() => root.render(createElement(App, { bridge, id: 'budget' })));
		expect(assistant.mode).toBe('review');
		expect(assistant.bridge).toBe(bridge);
		expect(shared.targets).toEqual([{ id: 'budget', format: 'xlsx' }]);
		act(() => root.unmount());
		expect(bridge.getSnapshot().targets).toEqual([]);
	});
});

describe('Vue', () => {
	const Editor = defineVueBinding({
		name: 'Editor',
		props: { theme: String, themeColors: Object, locale: String, collaboration: Object },
		contract: DEMO_CONTRACT,
		handle: DEMO_CONTRACT.handle,
		mount: mountDemo as never,
	});

	it('joins, rejoins a remounted editor, yields to the prop and manages pending edits', async () => {
		const editor = ref<DemoHandle>();
		const show = ref(true);
		const prop = ref<CollaborationOptions>();
		const mode = ref<'review' | 'read-only'>('review');
		let collaboration!: ReturnType<typeof vueCollaboration.useEditorCollaboration>;
		let assistant!: ReturnType<typeof vueAssistant.useEditorAssistant>;
		const app = createApp({
			setup() {
				collaboration = vueCollaboration.useEditorCollaboration(editor);
				assistant = vueAssistant.useEditorAssistant('xlsx', editor, () => ({
					tools,
					mode: mode.value,
				}));
				return () =>
					show.value ? h(Editor, { ref: editor, collaboration: prop.value as never }) : null;
			},
		});
		void collaboration?.join;
		app.mount(newHost());
		await nextTick();
		void collaboration.join(ROOM);
		shownEditors()[0]!.openRoom();
		expect(collaboration.state.value).toMatchObject({ active: true, owner: 'join' });
		show.value = false;
		await nextTick();
		expect(collaboration.state.value).toMatchObject({ mounted: false, active: false });
		expect(assistant.state.value.targets).toEqual([]);
		show.value = true;
		await nextTick();
		expect(shownEditors()[0]!.collaboration).toBe(ROOM);
		prop.value = PROP;
		await nextTick();
		shownEditors()[0]!.openRoom();
		expect(collaboration.state.value).toMatchObject({ owner: 'prop', roomId: 'from-prop' });
		prop.value = undefined;
		await nextTick();

		const edit = append(assistant);
		await vi.waitFor(() => expect(assistant.state.value.pending).toHaveLength(1));
		assistant.approve(assistant.state.value.pending[0]!.id);
		expect((await edit).changed).toBe(true);
		mode.value = 'read-only';
		await nextTick();
		expect(assistant.state.value.mode).toBe('read-only');
		mode.value = 'review';
		await nextTick();
		const late = append(assistant);
		await vi.waitFor(() => expect(assistant.state.value.pending).toHaveLength(1));
		app.unmount();
		expect((await late).changed).toBe(false);
	});
});

describe('Solid', () => {
	const Editor = createSolidBinding<
		DemoProps & { class?: string; editorRef?: (handle: DemoHandle) => void },
		DemoHandle,
		DemoProps,
		DemoBinding
	>({
		handle: DEMO_CONTRACT.handle,
		mount: mountDemo,
		contract: DEMO_CONTRACT,
		options: (props) => ({ collaboration: props.collaboration }),
	});

	it('joins, rejoins a remounted editor, yields to the prop and manages pending edits', async () => {
		const [editor, setEditor] = createSignal<DemoHandle>();
		const [show, setShow] = createSignal(true);
		const [prop, setProp] = createSignal<CollaborationOptions>();
		let collaboration!: ReturnType<typeof solidCollaboration.createEditorCollaboration>;
		let assistant!: ReturnType<typeof solidAssistant.createEditorAssistant>;
		// Shown by hand: in this setup `solid-js/web` inserts with Solid's server build, which never
		// updates what it inserted.
		const dispose = createSolidRoot((end) => {
			collaboration = solidCollaboration.createEditorCollaboration(editor);
			assistant = solidAssistant.createEditorAssistant('xlsx', editor, () => ({ tools }));
			const child = createMemo(() =>
				show()
					? Editor({
							editorRef: (handle) => setEditor(() => handle),
							get collaboration() {
								return prop();
							},
						})
					: document.createComment('hidden'),
			);
			const host = newHost();
			createRenderEffect(() => host.replaceChildren(child()));
			return end;
		});
		void collaboration.join(ROOM);
		shownEditors()[0]!.openRoom();
		expect(collaboration.state()).toMatchObject({ active: true, owner: 'join' });
		setShow(false);
		expect(collaboration.state()).toMatchObject({ mounted: false, active: false });
		setShow(true);
		expect(shownEditors()[0]!.collaboration).toBe(ROOM);
		setProp(() => PROP);
		shownEditors()[0]!.openRoom();
		expect(collaboration.state()).toMatchObject({ owner: 'prop' });
		setProp(undefined);

		const edit = append(assistant);
		await vi.waitFor(() => expect(assistant.state().pending).toHaveLength(1));
		assistant.approve(assistant.state().pending[0]!.id);
		expect((await edit).changed).toBe(true);
		const late = append(assistant);
		await vi.waitFor(() => expect(assistant.state().pending).toHaveLength(1));
		dispose();
		expect((await late).changed).toBe(false);
	});
});

// One object for good, whose properties change: `reactive`, a Solid store or props with getters.
describe('options that change in place', () => {
	const policy = () => normalizeAiPolicy({}, []);

	it('are followed in Solid, down to the policy', () => {
		const [mode, setMode] = createSignal<'review' | 'auto'>('review');
		const [edits, setEdits] = createSignal(true);
		const base = policy();
		const options = {
			tools,
			get mode() {
				return mode();
			},
			policy: {
				...base,
				features: {
					...base.features,
					get editFiles() {
						return edits();
					},
				},
			},
		};
		let state!: () => neutralAssistant.AssistantState;
		const dispose = createSolidRoot((end) => {
			({ state } = solidAssistant.createEditorAssistant(
				'xlsx',
				() => undefined,
				() => options,
			));
			return end;
		});
		expect(state().mode).toBe('review');
		setMode('auto');
		expect(state().mode).toBe('auto');
		setEdits(false);
		expect(state().mode).toBe('read-only');
		dispose();
	});

	it('are followed in Vue, down to the policy', async () => {
		const options = reactive({ mode: 'review' as 'review' | 'auto', policy: policy() });
		const scope = effectScope();
		const { state } = scope.run(() => vueAssistant.useEditorAssistant('xlsx', undefined, options))!;
		options.mode = 'auto';
		await nextTick();
		expect(state.value.mode).toBe('auto');
		options.policy.features.editFiles = false;
		await nextTick();
		expect(state.value.mode).toBe('read-only');
		scope.stop();
	});
});

describe('Angular', () => {
	it('follows a viewChild whose instance carries the handle, and ends with the component', async () => {
		const demo = demoEditor();
		const child = signal<{ handle: DemoHandle } | undefined>(undefined);
		const mode = signal<'review' | 'read-only'>('review');
		const destroyRef = new DestroyRef();
		const injector = new FakeInjector([{ provide: DestroyRef, useFactory: () => destroyRef }]);
		const { collaboration, assistant } = injector.run(() => ({
			collaboration: injectEditorCollaboration(fakeAngular, child),
			assistant: neutralAssistant.injectEditorAssistant(fakeAngular, 'xlsx', child, () => ({
				tools,
				mode: mode(),
			})),
		}));
		expect(collaboration.state()).toMatchObject({ mounted: false });
		child.set({ handle: demo.handle });
		demo.mount(newHost(), {});
		void collaboration.join(ROOM);
		demo.handle.element.openRoom();
		expect(collaboration.state()).toMatchObject({ active: true, owner: 'join' });
		expect(collaboration.leave()).toBe(true);
		mode.set('read-only');
		expect(assistant.state().mode).toBe('read-only');
		mode.set('review');
		const edit = append(assistant);
		await vi.waitFor(() => expect(assistant.state().pending).toHaveLength(1));
		destroyRef.destroy();
		expect((await edit).changed).toBe(false);
		demo.destroy();
	});
});
