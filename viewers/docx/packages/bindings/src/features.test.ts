// @vitest-environment jsdom
// The features beside the editor (collaboration, the assistant bridge, theme and locale defaults)
// in every framework, each over the real `<docx-editor>`.
import '@angular/compiler';
import { saveDocx, type DocumentModel } from 'docx-core';
import type { DocxCollaborationOptions, DocxEditorElement } from 'docx-web-component';
import {
	createBroadcastTransport,
	createCollabSession,
	transportProvider,
} from 'ooxml-core/collab';
import type { EditorAssistantOptions } from 'ooxml-ui/bindings/assistant';
import { COLLABORATION_PROP_MESSAGE } from 'ooxml-ui/bindings/collaboration';
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { createDocument } from '../../core/src/index';
import { mountEditor } from './index';
import { angularDecorators, angularSignals } from './test-support/angular-hosts';
import { reactHost, solidHost, svelteHost, vueHost } from './test-support/component-hosts';
import {
	editorOf,
	vanilla,
	webComponent,
	type FeatureHost,
	type HostProps,
	type MountHost,
} from './test-support/feature-host';

/** Waits long enough for the code an editor loads on first use, on a busy computer too. */
const waitFor = <T>(check: () => T | Promise<T>) => vi.waitFor(check, { timeout: 10_000 });

const COMPONENTS: [string, MountHost][] = [
	['React', reactHost],
	['Vue', vueHost],
	['Solid', solidHost],
	['Svelte', svelteHost],
	['Angular', angularDecorators],
	['Angular signals', angularSignals],
];
const EVERYWHERE: [string, MountHost][] = [
	...COMPONENTS,
	['vanilla', vanilla],
	['the web component', webComponent],
];

const open: (() => void)[] = [];
async function start(mount: MountHost, props: Partial<HostProps> = {}): Promise<FeatureHost> {
	const node = document.body.appendChild(document.createElement('div'));
	const host = await mount(node, { show: true, ...props });
	open.push(() => host.destroy());
	return host;
}
// The document tools load with the first call. They are large, and on a busy computer that can take
// longer than a test may wait for an edit to be proposed.
beforeAll(() => import('ooxml-core/automation'), 120_000);
afterEach(async () => {
	for (const close of open.splice(0).reverse()) close();
	// A non-English locale loads its strings on demand; let that finish before the next test.
	await vi.dynamicImportSettled();
	document.body.replaceChildren();
});

const model = (text: string): DocumentModel => {
	const document = createDocument();
	document.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text }] }];
	return document;
};
const textOf = (editor: DocxEditorElement) =>
	JSON.stringify(editor.documentModel?.blocks).match(/"text":"([^"]*)"/)?.[1];

it.each(EVERYWHERE)(
	'%s forwards and clears clock defaults on the same editor',
	async (_, mount) => {
		const clockDefaults = { language: 'en-GB', date: 'dd/MM/yyyy', time: 'HH:mm' };
		const host = await start(mount, { clockDefaults });
		const editor = editorOf();
		expect(editor.clockDefaults).toEqual(clockDefaults);
		await host.set({ clockDefaults: { time: 'H.mm' } });
		expect(editor.clockDefaults).toEqual({ time: 'H.mm' });
		await host.set({ clockDefaults: undefined });
		expect(editorOf()).toBe(editor);
		expect(editor.clockDefaults).toBeUndefined();
	},
);

describe.each(EVERYWHERE)('collaboration in %s', (name, mount) => {
	let rooms = 0;
	const room = (): DocxCollaborationOptions => ({
		roomId: `${name.replaceAll(' ', '-')}-${++rooms}`,
		user: { name: 'Ada' },
	});
	/** Somebody else who shares a document in the room, at once: alone, an editor waits a while. */
	async function colleague(roomId: string) {
		const session = createCollabSession({
			roomId,
			provider: transportProvider({
				transport: createBroadcastTransport({ roomId, prefix: 'ooxml-docx:' }),
			}),
			user: { name: 'Grace' },
			heartbeatMs: 0,
			syncGraceMs: 0,
			teardown: false,
		});
		const binding = mountEditor(document.body.appendChild(document.createElement('section')), {
			documentModel: model('Shared text'),
			collaboration: { session, intent: 'create' },
		});
		open.push(() => {
			binding.destroy();
			session.destroy();
		});
		// A window that joins must find the document there: an empty room refuses it.
		await waitFor(() => expect(session.doc.store.clients.size).toBeGreaterThan(0));
	}

	it('joins and leaves, and a remounted editor joins the same room again', async () => {
		const host = await start(mount);
		expect(host.collaboration()).toMatchObject({ mounted: true, owner: 'none', status: 'off' });
		const options: DocxCollaborationOptions = { ...room(), intent: 'join' };
		await colleague(options.roomId!);
		const joined = await host.sharing.join(options);
		expect(joined).toMatchObject({ active: true, owner: 'join', roomId: options.roomId });
		await waitFor(() => expect(host.collaboration().peers).toMatchObject([{ name: 'Grace' }]));
		const first = editorOf();
		await waitFor(() => expect(textOf(first)).toBe('Shared text'));

		await host.set({ show: false });
		await waitFor(() =>
			expect(host.collaboration()).toMatchObject({ mounted: false, active: false, peers: [] }),
		);
		expect(first.collaborationState.active).toBe(false);

		await host.set({ show: true });
		await waitFor(() => expect(host.collaboration()).toMatchObject({ mounted: true }));
		const second = editorOf();
		expect(second).not.toBe(first);
		expect(second.collaboration).toBe(options);
		await waitFor(() => {
			expect(host.collaboration()).toMatchObject({ active: true, owner: 'join' });
			expect(host.collaboration().peers).toMatchObject([{ name: 'Grace' }]);
			expect(textOf(second)).toBe('Shared text');
		});

		expect(host.sharing.leave()).toBe(true);
		await waitFor(() =>
			expect(host.collaboration()).toMatchObject({ active: false, owner: 'none' }),
		);
		expect(second.collaboration).toBeNull();
		expect(host.sharing.leave()).toBe(false);
	});

	it('refuses to join over the prop, and a prop set later takes the room over', async () => {
		const prop = room();
		const host = await start(mount, { collaboration: prop });
		await waitFor(() =>
			expect(host.collaboration()).toMatchObject({ active: true, owner: 'prop' }),
		);
		const wanted = room();
		await expect(host.sharing.join(wanted)).rejects.toThrow(COLLABORATION_PROP_MESSAGE);
		expect(host.sharing.leave()).toBe(false);
		expect(editorOf().collaboration).toBe(prop);
		expect(host.collaboration()).toMatchObject({ owner: 'prop', roomId: prop.roomId });

		await host.set({ collaboration: null });
		await host.sharing.join(wanted);
		expect(host.collaboration()).toMatchObject({ owner: 'join', roomId: wanted.roomId });
		const next = room();
		await host.set({ collaboration: next });
		await waitFor(() =>
			expect(host.collaboration()).toMatchObject({ owner: 'prop', roomId: next.roomId }),
		);
	});
});

/** One small edit tool, so these tests load no document engine: it replaces the document. */
const replaceText = {
	name: 'demo_replace',
	description: 'Replaces the document',
	version: 1,
	format: 'docx',
	extensions: ['.docx'],
	input: {},
	fileInput: {},
	jsonSchema: () => ({}),
	kind: 'edit',
	run: async () => ({ bytes: await saveDocx(model('After')) }),
} as const;
const options: EditorAssistantOptions = { tools: async () => [replaceText] };

describe.each(EVERYWHERE)('the assistant in %s', (_name, mount) => {
	const edit = (host: FeatureHost) => host.tools.call('demo_replace', { target: 'docx' });
	const pending = async (host: FeatureHost) => {
		await waitFor(() => expect(host.assistant().pending).toHaveLength(1));
		return host.assistant().pending[0]!;
	};

	it('holds an edit until a person decides, and gives it up with the editor', async () => {
		const host = await start(mount, { documentModel: model('Before'), assistant: options });
		await waitFor(() => expect(host.assistant().targets).toEqual([{ id: 'docx', format: 'docx' }]));
		expect((await host.tools.describe()).map((tool) => tool.name)).toEqual(['demo_replace']);

		const refused = edit(host);
		expect(host.tools.reject((await pending(host)).id)).toBe(true);
		expect(await refused).toMatchObject({ changed: false });
		expect(textOf(editorOf())).toBe('Before');

		const accepted = edit(host);
		const { id, before, after } = await pending(host);
		expect([before, after].every((bytes) => bytes instanceof Uint8Array)).toBe(true);
		expect(textOf(editorOf())).toBe('Before');
		expect(host.tools.approve(id)).toBe(true);
		expect(await accepted).toMatchObject({ changed: true });
		expect(textOf(editorOf())).toBe('After');

		const orphan = edit(host);
		await pending(host);
		await host.set({ show: false });
		expect(await orphan).toMatchObject({ changed: false });
		expect(host.assistant()).toMatchObject({ pending: [], targets: [] });
	});
});

it('serves the real Word tools for the real editor', async () => {
	const host = await start(reactHost, { documentModel: model('Before') });
	const names = (await host.tools.describe()).map((tool) => tool.name);
	expect(names).toContain('docx_set_run_text');
	const { result } = await host.tools.call('docx_find_text', {
		target: 'docx',
		params: { text: 'Before' },
	});
	const paragraphId = JSON.stringify(result).match(/"paragraphId":"([^"]+)"/)?.[1];
	const edit = host.tools.call('docx_set_run_text', {
		target: 'docx',
		params: { paragraphId, runIndex: 0, text: 'Rewritten' },
	});
	await waitFor(() => expect(host.assistant().pending).toHaveLength(1));
	expect(textOf(editorOf())).toBe('Before');
	host.tools.approve(host.assistant().pending[0]!.id);
	expect(await edit).toMatchObject({ changed: true });
	expect(textOf(editorOf())).toBe('Rewritten');
});

describe.each(COMPONENTS)('theme and locale defaults in %s', (_name, mount) => {
	const shown = () => {
		const { theme, locale, themeColors } = editorOf();
		return { theme, locale, primary: themeColors?.primary };
	};

	it('take the provider, follow it live in the same editor, and yield to a prop', async () => {
		const host = await start(mount, {
			defaults: { theme: 'dark', locale: 'de', themeColors: { primary: '#123456' } },
		});
		expect(host.defaults!()).toMatchObject({ theme: 'dark', locale: 'de' });
		expect(shown()).toEqual({ theme: 'dark', locale: 'de', primary: '#123456' });
		const editor = editorOf();
		await host.set({
			defaults: { theme: 'light', locale: 'fr', themeColors: { primary: '#abc' } },
		});
		expect(shown()).toEqual({ theme: 'light', locale: 'fr', primary: '#abc' });
		await host.set({ theme: 'auto', locale: 'es' });
		expect(shown()).toEqual({ theme: 'auto', locale: 'es', primary: '#abc' });
		// What the host and the provider both leave out goes back to the editor's own default.
		await host.set({ theme: undefined, locale: undefined, defaults: {} });
		expect(shown()).toEqual({ theme: 'auto', locale: 'en', primary: undefined });
		expect(editorOf()).toBe(editor);
	});

	it('change nothing without a provider', async () => {
		const host = await start(mount);
		expect(host.defaults!()).toEqual({});
		expect(shown()).toEqual({ theme: 'auto', locale: 'en', primary: undefined });
		expect(editorOf().themeColors).toBeUndefined();
		await host.set({ locale: 'de' });
		expect(shown()).toMatchObject({ theme: 'auto', locale: 'de' });
	});
});
