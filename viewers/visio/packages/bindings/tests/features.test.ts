// The collaboration hooks, the assistant and the defaults provider of every framework, over the
// real `<visio-viewer>` element.
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type ProviderFactory,
} from 'ooxml-core/collab';
import type { AutomationTool } from 'ooxml-core/automation';
import { createVsdx, editVsdx } from 'ooxml-core/visio';
import { sanitizeVisioPresence, VISIO_INITIAL_PRESENCE } from 'ooxml-core/visio/ui';
import type { VisioCollaborationOptions, VisioViewerElement } from 'ooxml-ui/visio';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { VISIO_DEFAULT_RULES } from '../src/common';
import { resolveDefaults } from 'ooxml-ui/bindings/defaults';
import { allPages, frameworkPages, type FeaturePage, type PageConfig } from './feature-pages';

/** Waits long enough for the code an editor loads on first use, on a busy computer too. */
const waitFor = <T>(check: () => T | Promise<T>) => vi.waitFor(check, { timeout: 10_000 });

let opened: FeaturePage | undefined;
const open = async (mountPage: (typeof allPages)[string], config: PageConfig) =>
	(opened = await mountPage(document.body.appendChild(document.createElement('div')), config));
afterEach(async () => {
	await opened?.destroy();
	opened = undefined;
	document.body.replaceChildren();
});
const viewer = () => document.querySelector('visio-viewer') as VisioViewerElement;

function rooms() {
	const hub = createMemoryHub();
	const options = (roomId: string, name: string) => ({
		roomId,
		// A fresh connection each time the room is opened, as a server would see.
		provider: ((context) =>
			transportProvider({ transport: hub.createTransport(roomId) })(context)) as ProviderFactory,
		user: { name },
	});
	return {
		options: (roomId: string): VisioCollaborationOptions => options(roomId, 'Ada'),
		/** Somebody else in the room, to see who joins it. */
		peer: (roomId: string) =>
			createCollabSession({
				...options(roomId, 'Grace'),
				sanitizePayload: sanitizeVisioPresence,
				initialPresence: VISIO_INITIAL_PRESENCE,
				heartbeatMs: 0,
				syncGraceMs: 0,
			}),
	};
}

/** Adds a rectangle; one small tool, so no framework's test loads the whole catalogue. */
let rectangles = 0;
const addRectangle = {
	name: 'add_rectangle',
	description: 'Adds a rectangle',
	version: 1,
	format: 'visio',
	extensions: [],
	input: {},
	fileInput: {},
	jsonSchema: () => ({}),
	kind: 'edit',
	run: async (bytes: Uint8Array) => ({
		bytes: (
			await editVsdx(bytes, [
				{
					type: 'create-rectangle',
					pageId: '0',
					shapeId: `${++rectangles}`,
					x: 2,
					y: 2,
					width: 1,
					height: 1,
				},
			])
		).bytes,
	}),
} as unknown as AutomationTool;
const tools = async () => [addRectangle];
const shapes = () => viewer().controller.state.document!.pages[0]!.shapes.length;
const pending = (page: FeaturePage) =>
	page.run(() => waitFor(() => expect(page.assistant().pending).toHaveLength(1)));

describe.each(Object.entries(allPages))('%s', (_name, mountPage) => {
	it('joins a room, joins it again after a remount, and leaves', async () => {
		const { options, peer } = rooms();
		const grace = peer('plan');
		const plan = options('plan');
		const page = await open(mountPage, { props: { document: null } });
		expect(page.sharing()).toMatchObject({ mounted: true, status: 'off', owner: 'none' });
		try {
			const state = await page.run(() => page.join(plan));
			expect(state).toMatchObject({ active: true, roomId: 'plan', owner: 'join' });
			await page.run(() =>
				waitFor(() => expect(page.sharing().peers).toMatchObject([{ name: 'Grace' }])),
			);
			const first = viewer();

			await page.update({ show: false, props: { document: null } });
			expect(page.sharing()).toMatchObject({ mounted: false, active: false });
			await waitFor(() => expect(grace.peers()).toHaveLength(0));
			await page.update({ props: { document: null } });
			expect(viewer()).not.toBe(first);
			expect(viewer().collaboration).toBe(plan);
			await page.run(() =>
				waitFor(() =>
					expect(page.sharing()).toMatchObject({
						active: true,
						roomId: 'plan',
						owner: 'join',
						peers: [{ name: 'Grace' }],
					}),
				),
			);
			expect(grace.peers()).toMatchObject([{ userName: 'Ada' }]);

			expect(await page.run(() => page.leave())).toBe(true);
			expect(page.sharing()).toMatchObject({ active: false, owner: 'none' });
			expect(viewer().collaboration).toBeNull();
		} finally {
			grace.destroy();
		}
	});

	it('lets the collaboration prop win over join', async () => {
		const { options } = rooms();
		const prop = options('from-prop');
		const page = await open(mountPage, { props: { document: null, collaboration: prop } });
		await page.run(() => waitFor(() => expect(page.sharing().active).toBe(true)));
		expect(page.sharing()).toMatchObject({ owner: 'prop', roomId: 'from-prop' });
		await page.run(() => expect(page.join(options('other'))).rejects.toThrow('collaboration prop'));
		expect(page.sharing().error?.message).toContain('collaboration prop');
		expect(await page.run(() => page.leave())).toBe(false);
		expect(viewer().collaboration).toBe(prop);

		await page.update({ props: { document: null, collaboration: null } });
		expect(page.sharing()).toMatchObject({ active: false, owner: 'none' });
		await page.run(() => page.join(options('plan')));
		expect(page.sharing()).toMatchObject({ owner: 'join', roomId: 'plan' });
		await page.update({ props: { document: null, collaboration: prop } });
		await page.run(() => waitFor(() => expect(page.sharing().roomId).toBe('from-prop')));
		expect(page.sharing().owner).toBe('prop');
		await page.update({ props: { document: null, collaboration: null } });
		expect(page.sharing()).toMatchObject({ active: false, owner: 'none' });
	});

	it('holds an assistant edit until it is approved, and drops it on reject and unmount', async () => {
		const page = await open(mountPage, { assistant: { tools } });
		const bytes = await createVsdx();
		await page.run(() => viewer().load(bytes, 'Plan.vsdx'));
		expect(page.assistant().targets).toEqual([{ id: 'visio', format: 'visio' }]);
		const call = () => page.call('add_rectangle', { target: 'visio' });

		const rejected = call();
		await pending(page);
		expect(shapes()).toBe(0);
		await page.run(() => page.reject(page.assistant().pending[0]!.id));
		expect((await rejected).changed).toBe(false);
		expect(shapes()).toBe(0);

		const approved = call();
		await pending(page);
		await page.run(async () => {
			page.approve(page.assistant().pending[0]!.id);
			expect((await approved).changed).toBe(true);
		});
		expect(shapes()).toBe(1);

		const late = call();
		await pending(page);
		await page.update({ show: false, assistant: { tools } });
		expect((await late).changed).toBe(false);
		expect(page.assistant()).toMatchObject({ targets: [], pending: [] });
	});

	it('follows the assistant options', async () => {
		const page = await open(mountPage, { assistant: { tools } });
		expect(page.assistant().mode).toBe('review');
		await page.update({ assistant: { tools, mode: 'read-only', id: 'plan' } });
		expect(page.assistant().mode).toBe('read-only');
		expect(page.assistant().targets).toEqual([{ id: 'plan', format: 'visio' }]);
	});
});

describe.each(Object.entries(frameworkPages))('%s defaults', (_name, mountPage) => {
	const look = () => {
		const { theme, themeColors, locale } = viewer();
		return { theme, themeColors, locale };
	};
	const UNTOUCHED = { theme: 'auto', themeColors: null, locale: '' };

	it('changes nothing without a provider, or with one that gives nothing', async () => {
		await open(mountPage, {});
		expect(look()).toEqual(UNTOUCHED);
		expect(viewer().getAttributeNames()).not.toContain('locale');
		await opened!.destroy();
		await open(mountPage, { defaults: {} });
		expect(look()).toEqual(UNTOUCHED);
		expect(viewer().getAttributeNames()).not.toContain('locale');
	});

	it('gives the viewer the provider values, live, on the same element', async () => {
		const page = await open(mountPage, {
			defaults: {
				theme: 'dark',
				locale: 'de',
				themeColors: { primary: '#123456', card: '#fafafa' },
			},
		});
		expect(look()).toEqual({
			theme: 'dark',
			locale: 'de',
			themeColors: { accent: '#123456', surface: '#fafafa' },
		});
		const element = viewer();
		expect(element.style.getPropertyValue('--vv-accent')).toBe('#123456');
		await page.update({ defaults: { theme: 'light', locale: 'fr', themeColors: { ring: 'red' } } });
		expect(look()).toEqual({ theme: 'light', locale: 'fr', themeColors: { focus: 'red' } });
		expect(element.style.getPropertyValue('--vv-accent')).toBe('');
		// What the provider drops goes back to the untouched look.
		await page.update({ defaults: {} });
		expect(look()).toEqual(UNTOUCHED);
		expect(element.style.getPropertyValue('--vv-focus')).toBe('');
		expect(element.hasAttribute('data-office-theme')).toBe(false);
		expect(viewer()).toBe(element);
	});

	it('lets an explicit prop win', async () => {
		const defaults = { theme: 'dark', locale: 'de', themeColors: { primary: 'red' } } as const;
		const page = await open(mountPage, {
			defaults,
			props: { theme: 'light', locale: 'fr', themeColors: { ink: 'blue' } },
		});
		const own = { theme: 'light', locale: 'fr', themeColors: { ink: 'blue' } };
		expect(look()).toEqual(own);
		await page.update({ defaults: { ...defaults, locale: 'it' }, props: { ...own } as never });
		expect(look()).toEqual(own);
		await page.update({ defaults });
		expect(look()).toEqual({ theme: 'dark', locale: 'de', themeColors: { accent: 'red' } });
	});
});

it('shows the hook state in Svelte markup while the viewer hides and returns', async () => {
	const props = { document: null };
	const page = await open(allPages.svelte!, { props });
	const text = () => document.querySelector('p')!.textContent;
	await page.join(rooms().options('plan'));
	await waitFor(() => expect(text()).toContain('connected'));
	await page.update({ show: false, props });
	await waitFor(() => expect(text()).toContain('off'));
	await page.update({ props });
	await waitFor(() => expect(text()).toContain('connected'));
});

it('maps every shared colour onto the Visio colour with the same role, by identity', () => {
	const themeColors = {
		background: '1',
		foreground: '2',
		card: '3',
		primary: '4',
		primaryForeground: '5',
		primaryInk: '6',
		secondary: '7',
		muted: 'not a Visio text colour',
		mutedForeground: '8',
		accent: '9',
		destructive: '10',
		border: '11',
		ring: undefined,
	};
	const resolve = () =>
		resolveDefaults({ themeColors: undefined }, { themeColors }, VISIO_DEFAULT_RULES);
	expect(resolve().themeColors).toEqual({
		background: '1',
		ink: '2',
		surface: '3',
		accent: '4',
		accentInk: '5',
		accentText: '6',
		secondary: '7',
		muted: '8',
		accentSoft: '9',
		danger: '10',
		border: '11',
	});
	expect(resolve().themeColors).toBe(resolve().themeColors);
});

it('runs the real Visio tools against the real element', async () => {
	const page = await open(allPages.vanilla!, {});
	const bytes = await createVsdx();
	await viewer().load(bytes, 'Plan.vsdx');
	const edit = page.call('visio_edit', {
		target: 'visio',
		params: {
			edits: [
				{
					type: 'create-rectangle',
					pageId: '0',
					shapeId: '1',
					x: 2,
					y: 2,
					width: 1,
					height: 1,
					text: 'Start',
				},
			],
		},
	});
	await vi.waitFor(() => expect(page.assistant().pending).toHaveLength(1), { timeout: 20_000 });
	expect(page.assistant().pending[0]).toMatchObject({ tool: 'visio_edit', format: 'visio' });
	expect(shapes()).toBe(0);
	page.approve(page.assistant().pending[0]!.id);
	expect((await edit).changed).toBe(true);
	expect(shapes()).toBe(1);
	const { result } = await page.call('visio_inspect', { target: 'visio' });
	expect(JSON.stringify(result)).toContain('Start');
});
