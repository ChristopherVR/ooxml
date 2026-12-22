// @vitest-environment jsdom
// Collaboration, the assistant and the theme and locale defaults in every framework, over the real
// `<xlsx-editor>`. Each framework supplies one small host (an application with a provider, the
// editor and both hooks); the checks are the same for all.
import '@angular/compiler';
import {
	Component,
	ViewChild,
	createComponent,
	provideZonelessChangeDetection,
	signal,
	viewChild,
	type Type,
} from '@angular/core';
import { createApplication } from '@angular/platform-browser';
import { StrictMode, act, createElement, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import {
	createComponent as createSolidComponent,
	createMemo,
	createRenderEffect,
	createRoot as createSolidRoot,
	createSignal,
} from 'solid-js';
import { flushSync, mount, unmount } from 'svelte';
import { createApp, h, nextTick, shallowRef } from 'vue';
import { afterEach, beforeAll, beforeEach, describe, expect, it, vi } from 'vitest';
import { createWorkbook, getCell, saveXlsx } from '@christophervr/xlsx-core';
import { COLLABORATION_PROP_MESSAGE } from 'ooxml-ui/bindings/collaboration';
import type { AssistantCommands } from 'ooxml-ui/bindings/assistant';
import {
	defineXlsxEditor,
	type XlsxCollaborationOptions,
	type XlsxEditorElement,
} from 'xlsx-web-component';
import {
	SpreadsheetEditorComponent,
	SpreadsheetEditorSignalsComponent,
	injectExcelAssistant,
	injectExcelCollaboration,
	provideOfficeDefaults,
} from './angular';
import {
	createAssistantBridge,
	type AssistantState,
	type EditorAssistantOptions,
	type EditorCollaborationState,
	type OfficeDefaults,
} from './common';
import FeaturesHost from './FeaturesHost.fixture.svelte';
import {
	createExcelAssistant,
	createExcelCollaboration,
	mountEditor,
	type EditorBinding,
	type EditorHandle,
	type EditorProps,
} from './index';
import * as react from './react';
import * as solid from './solid';
import { rawState } from './test-svelte-props.svelte';
import * as vue from './vue';

/** What the host application shows; `defaults` absent means no provider at all. */
interface Page {
	show?: boolean;
	defaults?: OfficeDefaults | undefined;
	editorProps?: EditorProps;
	assistantOptions?: EditorAssistantOptions;
}
interface Host {
	/** Re-renders the application with other props. */
	draw(page: Page): Promise<void>;
	sharing(): EditorCollaborationState;
	join(options: XlsxCollaborationOptions): Promise<EditorCollaborationState>;
	leave(): boolean;
	assistant(): AssistantState;
	readonly commands: AssistantCommands;
	unmount(): Promise<void>;
}

const reactAct = globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean };
let edited: Uint8Array;
beforeAll(async () => {
	defineXlsxEditor();
	edited = new Uint8Array(await saveXlsx(createWorkbook({ sheets: ['Edited'] })));
});
beforeEach(() => void (reactAct.IS_REACT_ACT_ENVIRONMENT = true));
// The document tools load with the first call. They are large, and on a busy computer that can take
// longer than a test may wait for an edit to be proposed.
beforeAll(() => import('ooxml-core/automation'), 120_000);
afterEach(() => {
	delete reactAct.IS_REACT_ACT_ENVIRONMENT;
	document.body.replaceChildren();
});
const newHost = () => document.body.appendChild(document.createElement('div'));
const shown = () => document.querySelector('xlsx-editor:not([data-peer])') as XlsxEditorElement;
const settle = () => new Promise<void>((resolve) => setTimeout(resolve, 0));

async function reactHost(first: Page): Promise<Host> {
	let sharing!: ReturnType<typeof react.useExcelCollaboration>;
	let assistant!: ReturnType<typeof react.useExcelAssistant>;
	function App({ show = true, defaults, editorProps, assistantOptions }: Page) {
		const editor = useRef<EditorHandle>(null);
		sharing = react.useExcelCollaboration(editor);
		assistant = react.useExcelAssistant(editor, assistantOptions);
		const child = show
			? createElement(react.SpreadsheetEditor, { ...editorProps, ref: editor })
			: null;
		return defaults ? createElement(react.OfficeDefaultsProvider, defaults, child) : child;
	}
	const root = createRoot(newHost());
	const draw = (page: Page) =>
		act(async () => root.render(createElement(StrictMode, null, createElement(App, page))));
	await draw(first);
	return {
		draw,
		sharing: () => sharing,
		join: (options) => sharing.join(options),
		leave: () => sharing.leave(),
		assistant: () => assistant,
		get commands() {
			return assistant;
		},
		unmount: () => act(async () => root.unmount()),
	};
}

async function vueHost(first: Page): Promise<Host> {
	const page = shallowRef(first);
	const editor = shallowRef<EditorHandle>();
	let sharing!: ReturnType<typeof vue.useExcelCollaboration>;
	let assistant!: ReturnType<typeof vue.useExcelAssistant>;
	const app = createApp({
		setup() {
			sharing = vue.useExcelCollaboration(editor);
			assistant = vue.useExcelAssistant(editor, () => page.value.assistantOptions ?? {});
			return () => {
				const { show = true, defaults, editorProps } = page.value;
				const child = show
					? h(vue.SpreadsheetEditor, { ...(editorProps as object), ref: editor })
					: null;
				return defaults
					? h(vue.OfficeDefaultsProvider, defaults as object, { default: () => child })
					: child;
			};
		},
	});
	app.mount(newHost());
	await nextTick();
	return {
		async draw(next) {
			page.value = next;
			await nextTick();
		},
		sharing: () => sharing.state.value,
		join: sharing.join,
		leave: sharing.leave,
		assistant: () => assistant.state.value,
		commands: assistant,
		unmount: async () => app.unmount(),
	};
}

async function solidHost(first: Page): Promise<Host> {
	const [page, setPage] = createSignal(first);
	const [editor, setEditor] = createSignal<EditorHandle>();
	let sharing!: ReturnType<typeof solid.createExcelCollaboration>;
	let assistant!: ReturnType<typeof solid.createExcelAssistant>;
	const child = () => {
		const visible = createMemo(() => page().show ?? true);
		const prop = <K extends keyof EditorProps>(key: K) => page().editorProps?.[key];
		const node = createMemo(() =>
			visible()
				? solid.SpreadsheetEditor({
						editorRef: (handle) => setEditor(() => handle),
						get workbook() {
							return prop('workbook');
						},
						get theme() {
							return prop('theme');
						},
						get locale() {
							return prop('locale');
						},
						get collaboration() {
							return prop('collaboration');
						},
					})
				: undefined,
		);
		const host = newHost();
		createRenderEffect(() => {
			const shownNode = node() as Node | undefined;
			host.replaceChildren(...(shownNode ? [shownNode] : []));
		});
		return undefined;
	};
	const dispose = createSolidRoot((end) => {
		sharing = solid.createExcelCollaboration(editor);
		assistant = solid.createExcelAssistant(editor, () => page().assistantOptions ?? {});
		if (!first.defaults) child();
		else
			createSolidComponent(solid.OfficeDefaultsProvider, {
				get theme() {
					return page().defaults?.theme;
				},
				get locale() {
					return page().defaults?.locale;
				},
				get themeColors() {
					return page().defaults?.themeColors;
				},
				get children() {
					return child();
				},
			});
		return end;
	});
	return {
		draw: async (next) => void setPage(next),
		sharing: () => sharing.state(),
		join: sharing.join,
		leave: sharing.leave,
		assistant: () => assistant.state(),
		commands: assistant,
		unmount: async () => dispose(),
	};
}

async function svelteHost(first: Page): Promise<Host> {
	const page = rawState(first);
	const props: Page = {
		get show() {
			return page.current.show ?? true;
		},
		get defaults() {
			return page.current.defaults;
		},
		get editorProps() {
			return page.current.editorProps ?? {};
		},
		get assistantOptions() {
			return page.current.assistantOptions ?? {};
		},
	};
	const component = mount(FeaturesHost, { target: newHost(), props }) as unknown as {
		sharing: ReturnType<typeof import('./svelte').useExcelCollaboration>;
		assistant: ReturnType<typeof import('./svelte').useExcelAssistant>;
	};
	flushSync();
	return {
		async draw(next) {
			page.current = next;
			flushSync();
		},
		sharing: () => component.sharing.state,
		join: component.sharing.join,
		leave: component.sharing.leave,
		assistant: () => component.assistant.state,
		commands: component.assistant,
		unmount: async () => void (await unmount(component)),
	};
}

const EDITOR_TEMPLATE = (selector: string) => `@if (page().show ?? true) {
	<${selector}
		[workbook]="page().editorProps?.workbook"
		[theme]="page().editorProps?.theme"
		[locale]="page().editorProps?.locale"
		[collaboration]="page().editorProps?.collaboration" />
}`;
abstract class AngularPage {
	readonly page = signal<Page>({});
	abstract readonly sharing: ReturnType<typeof injectExcelCollaboration>;
	abstract readonly assistant: ReturnType<typeof injectExcelAssistant>;
}
// `isSignal` is what Angular's compiler adds to a `viewChild` query; these hosts are JIT-compiled.
const SIGNAL_QUERY = { isSignal: true } as object;
@Component({
	selector: 'decorated-page',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: EDITOR_TEMPLATE('spreadsheet-editor'),
})
class DecoratedPage extends AngularPage {
	@ViewChild(SpreadsheetEditorComponent, SIGNAL_QUERY)
	readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor);
	readonly assistant = injectExcelAssistant(this.editor, () => this.page().assistantOptions ?? {});
}
@Component({
	selector: 'signals-page',
	standalone: true,
	imports: [SpreadsheetEditorSignalsComponent],
	template: EDITOR_TEMPLATE('spreadsheet-editor-signals'),
})
class SignalsPage extends AngularPage {
	@ViewChild(SpreadsheetEditorSignalsComponent, SIGNAL_QUERY)
	readonly editor = viewChild(SpreadsheetEditorSignalsComponent);
	readonly sharing = injectExcelCollaboration(this.editor);
	readonly assistant = injectExcelAssistant(this.editor, () => this.page().assistantOptions ?? {});
}

const angularHost =
	(type: Type<AngularPage>) =>
	async (first: Page): Promise<Host> => {
		const defaults = signal(first.defaults ?? {});
		const app = await createApplication({
			providers: [
				provideZonelessChangeDetection(),
				...(first.defaults ? [provideOfficeDefaults(defaults)] : []),
			],
		});
		const component = createComponent(type, {
			environmentInjector: app.injector,
			hostElement: newHost(),
		});
		const { instance } = component;
		const draw = async (next: Page) => {
			instance.page.set(next);
			defaults.set(next.defaults ?? {});
			app.tick();
			await app.whenStable();
		};
		instance.page.set(first);
		app.attachView(component.hostView);
		await draw(first);
		return {
			draw,
			sharing: () => instance.sharing.state(),
			join: instance.sharing.join,
			leave: instance.sharing.leave,
			assistant: () => instance.assistant.state(),
			commands: instance.assistant,
			unmount: async () => app.destroy(),
		};
	};

/** Plain JavaScript; `followed` picks what the host hands to `follow`. */
const vanillaHost =
	(followed: (binding: EditorBinding) => unknown) =>
	async (first: Page): Promise<Host> => {
		const sharing = createExcelCollaboration();
		const assistant = createExcelAssistant(first.assistantOptions);
		let editor: EditorBinding | undefined;
		const draw = async ({ show = true, editorProps, assistantOptions }: Page) => {
			assistant.update(assistantOptions ?? {});
			if (!show) {
				editor?.destroy();
				editor = undefined;
			} else if (editor) editor.update(editorProps ?? {});
			else {
				editor = mountEditor(newHost(), editorProps);
				sharing.follow(followed(editor));
				assistant.follow(followed(editor));
			}
		};
		await draw(first);
		return {
			draw,
			sharing: sharing.getSnapshot,
			join: sharing.join,
			leave: sharing.leave,
			assistant: assistant.getSnapshot,
			commands: assistant,
			async unmount() {
				editor?.destroy();
				sharing.release();
				assistant.release();
			},
		};
	};

const FRAMEWORKS: Record<string, (page: Page) => Promise<Host>> = {
	React: reactHost,
	Vue: vueHost,
	Solid: solidHost,
	Svelte: svelteHost,
	Angular: angularHost(DecoratedPage),
	'Angular signals': angularHost(SignalsPage),
	'vanilla (binding)': vanillaHost((binding) => binding),
	'vanilla (element)': vanillaHost((binding) => binding.element),
};
const COMPONENTS = Object.entries(FRAMEWORKS).filter(([name]) => !name.startsWith('vanilla'));

/** Waits inside React's `act`, so its updates are flushed too; the others do not mind. */
const until = (check: () => void) => act(() => vi.waitFor(check, { timeout: 8000 }));
const room = (): XlsxCollaborationOptions => ({
	roomId: `features-${Math.random().toString(36).slice(2, 10)}`,
	user: { name: 'Ada', color: '#2563eb' },
});

/** Changes the whole workbook, so a fast fake still goes through the element's own save and load. */
const editTool = {
	name: 'fake_edit',
	description: 'Replaces the workbook',
	version: 1,
	format: 'xlsx',
	extensions: [],
	input: {},
	fileInput: {},
	jsonSchema: () => ({}),
	kind: 'edit',
	run: async () => ({ bytes: edited }),
} as const;
const tools = async () => [editTool];
const sheetName = () => shown().workbook?.sheets[0]?.name;

describe.each(Object.entries(FRAMEWORKS))('%s', (_name, create) => {
	it('joins, rejoins a remounted editor and leaves', async () => {
		const options = room();
		const workbook = createWorkbook({ sheets: ['Plan'] });
		const page: Page = { editorProps: { workbook } };
		const host = await create(page);
		expect(host.sharing()).toMatchObject({ mounted: true, active: false, owner: 'none' });
		await act(() => host.join(options));
		expect(host.sharing()).toMatchObject({ active: true, owner: 'join', roomId: options.roomId });

		// Somebody else in the room, through the element alone.
		const peer = document.createElement('xlsx-editor') as XlsxEditorElement;
		peer.dataset['peer'] = '';
		document.body.append(peer);
		peer.newWorkbook();
		peer.collaboration = { ...options, intent: 'join', user: { name: 'Grace', color: '#dc2626' } };
		await until(() => expect(host.sharing().peers.map((p) => p.name)).toEqual(['Grace']));

		const before = shown();
		await host.draw({ ...page, show: false });
		expect(before.isConnected).toBe(false);
		expect(before.collaborationState.active).toBe(false);
		expect(host.sharing()).toMatchObject({ mounted: false, active: false });
		await host.draw(page);
		expect(shown()).not.toBe(before);
		expect(shown().collaboration).toBe(options);
		await until(() =>
			expect(host.sharing()).toMatchObject({ active: true, owner: 'join', roomId: options.roomId }),
		);
		await until(() => expect(host.sharing().peers).toHaveLength(1));

		let left = false;
		await act(async () => void (left = host.leave()));
		expect(left).toBe(true);
		expect(host.sharing()).toMatchObject({ active: false, owner: 'none' });
		await host.draw({ ...page, show: false });
		await host.draw(page);
		expect(shown().collaboration).toBeNull();
		peer.collaboration = null;
		await host.unmount();
	}, 30_000);

	it('refuses join while the prop is set, and a prop set later takes over', async () => {
		const workbook = createWorkbook();
		const prop = room();
		const host = await create({ editorProps: { workbook, collaboration: prop } });
		await until(() => expect(host.sharing()).toMatchObject({ active: true, owner: 'prop' }));
		await act(() => expect(host.join(room())).rejects.toThrow(COLLABORATION_PROP_MESSAGE));
		expect(host.sharing().error?.message).toBe(COLLABORATION_PROP_MESSAGE);
		expect(shown().collaboration).toBe(prop);
		expect(host.leave()).toBe(false);

		await host.draw({ editorProps: { workbook } });
		await until(() => expect(host.sharing().owner).toBe('none'));
		await act(() => host.join(room()));
		await host.draw({ editorProps: { workbook, collaboration: prop } });
		await until(() =>
			expect(host.sharing()).toMatchObject({ active: true, owner: 'prop', roomId: prop.roomId }),
		);
		await host.unmount();
	}, 30_000);

	it('holds an edit until approved, drops a rejected one and rejects on unmount', async () => {
		const page: Page = {
			editorProps: { workbook: createWorkbook({ sheets: ['Plan'] }) },
			assistantOptions: { tools },
		};
		const host = await create(page);
		expect(host.assistant()).toMatchObject({
			targets: [{ id: 'xlsx', format: 'xlsx' }],
			mode: 'review',
		});
		const propose = async () => {
			const edit = host.commands.call('fake_edit', { target: 'xlsx' });
			await until(() => expect(host.assistant().pending).toHaveLength(1));
			return { edit, id: host.assistant().pending[0]!.id };
		};
		const first = await propose();
		expect(sheetName()).toBe('Plan');
		await act(async () => {
			host.commands.reject(first.id);
			expect(await first.edit).toMatchObject({ changed: false, result: { discarded: true } });
		});
		expect(sheetName()).toBe('Plan');

		const late = await propose();
		await host.draw({ ...page, show: false });
		expect((await late.edit).changed).toBe(false);
		expect(host.assistant()).toMatchObject({ pending: [], targets: [] });
		await host.draw(page);

		const second = await propose();
		await act(async () => {
			host.commands.approve(second.id);
			expect((await second.edit).changed).toBe(true);
		});
		expect(sheetName()).toBe('Edited');
		expect(host.assistant().pending).toEqual([]);

		await host.draw({ ...page, assistantOptions: { tools, mode: 'read-only' } });
		expect(host.assistant().mode).toBe('read-only');
		await host.draw(page);
		const last = await propose();
		await host.unmount();
		expect((await last.edit).changed).toBe(false);
	}, 30_000);

	it('keeps the plain defaults without a provider', async () => {
		const host = await create({});
		expect(shown()).toMatchObject({ locale: 'en', theme: 'auto', themeColors: {} });
		await host.draw({ editorProps: { locale: 'fr', theme: 'dark' } });
		expect(shown()).toMatchObject({ locale: 'fr', theme: 'dark' });
		await host.draw({});
		expect(shown()).toMatchObject({ locale: 'en', theme: 'auto' });
		await host.unmount();
	});
});

describe.each(COMPONENTS)('%s defaults', (_name, create) => {
	it('reach the element, lose to a prop and change live on the same element', async () => {
		const host = await create({
			defaults: { theme: 'dark', locale: 'de', themeColors: { primary: '#123456' } },
		});
		const element = shown();
		expect(element).toMatchObject({
			theme: 'dark',
			locale: 'de',
			themeColors: { primary: '#123456' },
		});
		await host.draw({ defaults: { theme: 'light', locale: 'fr' } });
		await settle();
		expect(shown()).toBe(element);
		expect(element).toMatchObject({ theme: 'light', locale: 'fr' });
		expect(element.themeColors).toEqual({});
		await host.draw({ defaults: { theme: 'light', locale: 'fr' }, editorProps: { locale: 'es' } });
		expect(element).toMatchObject({ theme: 'light', locale: 'es' });
		await host.draw({ defaults: { locale: 'de' }, editorProps: { theme: 'dark' } });
		expect(shown()).toBe(element);
		expect(element).toMatchObject({ theme: 'dark', locale: 'de' });
		await host.draw({ defaults: {} });
		expect(element).toMatchObject({ theme: 'auto', locale: 'en' });
		await host.unmount();
	});
});

describe('the plain element and the real tools', () => {
	it('follows an <xlsx-editor> the host made, and edits it with xlsx_set_cells', async () => {
		const element = document.createElement('xlsx-editor') as XlsxEditorElement;
		document.body.append(element);
		element.newWorkbook();
		const bridge = createAssistantBridge();
		const assistant = createExcelAssistant({ bridge, id: 'budget' });
		assistant.follow(element);
		const sharing = createExcelCollaboration();
		sharing.follow(element);
		expect(sharing.getSnapshot().mounted).toBe(true);
		const names = (await assistant.describe()).map((tool) => tool.name);
		expect(names).toContain('xlsx_set_cells');
		const value = () => getCell(element.workbook!.sheets[0]!, 0, 0)?.value;
		const params = { sheetIndex: 0, cells: [{ address: 'A1', input: '42' }] };
		const edit = assistant.call('xlsx_set_cells', { target: 'budget', params });
		await vi.waitFor(() => expect(bridge.getSnapshot().pending).toHaveLength(1), 10_000);
		expect(value()).toBeUndefined();
		bridge.approve(bridge.getSnapshot().pending[0]!.id);
		expect(await edit).toMatchObject({ target: 'budget', changed: true });
		expect(value()).toBe(42);

		await sharing.join(room());
		await expect(assistant.call('xlsx_set_cells', { target: 'budget', params })).rejects.toThrow(
			/room/,
		);
		expect(sharing.leave()).toBe(true);
		assistant.release();
		sharing.release();
	}, 30_000);
});
