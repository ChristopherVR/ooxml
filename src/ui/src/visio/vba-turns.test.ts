// @vitest-environment jsdom
// No file is written from the middle of a macro of the drawing.
import type { DocumentStorage } from 'ooxml-core/embedding';
import { createVsdx, editVsdx, parseVsdx } from 'ooxml-core/visio';
import { afterEach, beforeEach, expect, it, vi } from 'vitest';
import {
	endsAfter,
	macroOf,
	pause,
	useTestSandbox,
	withTwoSteps,
} from '../vba/__fixtures__/half-way';
import { mountViewer } from './binding';
import { ViewerAutoRecover } from './viewer-autorecover';
import { ViewerLive } from './viewer-live';

const SLOW = { timeout: 10_000 };
const urls = { create: URL.createObjectURL, revoke: URL.revokeObjectURL };
beforeEach(() => {
	useTestSandbox();
	vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
});
afterEach(() => {
	Object.assign(URL, { createObjectURL: urls.create, revokeObjectURL: urls.revoke });
	document.body.replaceChildren();
	vi.restoreAllMocks();
});

const box = (shapeId: string, text: string) => ({
	type: 'create-rectangle' as const,
	pageId: '0',
	shapeId,
	x: 2,
	y: Number(shapeId),
	width: 1,
	height: 1,
	text,
});
const shown = (document: { pages: { shapes: { text?: { plainText: string } }[] }[] } | null) =>
	document!.pages[0]!.shapes.map(({ text }) => text?.plainText);
const texts = async (bytes: Uint8Array | undefined) => shown((await parseVsdx(bytes!)) as never);
const DONE = ['first', 'second'];

async function open() {
	const bytes = await withTwoSteps(
		'visio',
		(await editVsdx(await createVsdx(), [box('1', 'one'), box('2', 'two')])).bytes,
		'ActivePage.Shapes(1).Text = "first"',
		'ActivePage.Shapes(2).Text = "second"',
	);
	const lives = vi.spyOn(ViewerLive.prototype, 'sync');
	const recoveries = vi.spyOn(ViewerAutoRecover.prototype, 'configure');
	const viewer = mountViewer(document.body.appendChild(document.createElement('div')));
	const { controller, element } = viewer;
	vi.spyOn(controller, 'parser').mockImplementation(parseVsdx);
	type Edit = (bytes: Uint8Array, commands: Parameters<typeof editVsdx>[1]) => Promise<unknown>;
	vi.spyOn(controller as unknown as { editor: Edit }, 'editor').mockImplementation(
		async (source, commands) => {
			const result = await editVsdx(source, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
	);
	await element.load(bytes, 'Plan.vsdm');
	const recover = recoveries.mock.contexts[0] as ViewerAutoRecover;
	recover.configure(true, 10);
	const root = element.shadowRoot!;
	return {
		recover,
		viewer,
		element,
		controller,
		root,
		macro: macroOf(element),
		live: (lives.mock.contexts[0] as unknown as { viewer: ViewerLive['viewer'] }).viewer,
		press: () =>
			root.querySelector<HTMLButtonElement>('[data-backstage-action="download"]')!.click(),
	};
}
type Opened = Awaited<ReturnType<typeof open>>;
async function halfWay() {
	const t = await open();
	await t.macro.start();
	expect(shown(t.element.document as never)).toEqual(['first', 'two']);
	return t;
}

const bytesOf = (blob: Blob) =>
	new Promise<Uint8Array>((resolve) => {
		const reader = new FileReader();
		reader.onload = () => resolve(new Uint8Array(reader.result as ArrayBuffer));
		reader.readAsArrayBuffer(blob);
	});
async function stored(t: Opened) {
	const save = vi.fn<DocumentStorage['save']>(async () => undefined);
	t.element.storage = { save };
	t.press();
	await expect.poll(() => save.mock.calls.length, SLOW).toBe(1);
	return save.mock.calls[0]![0];
}
async function downloaded(t: Opened) {
	const blobs: Blob[] = [];
	Object.assign(URL, {
		createObjectURL: (blob: Blob) => 'blob:' + blobs.push(blob),
		revokeObjectURL: () => undefined,
	});
	t.press();
	await expect.poll(() => blobs.length, SLOW).toBe(1);
	return bytesOf(blobs[0]!);
}
const keeper = () => ({
	writeRecovery: vi.fn(async (_entry: { bytes: Uint8Array }) => undefined),
	readRecovery: async () => undefined,
	clearRecovery: async () => undefined,
});
async function recovered(t: Opened) {
	const recovery = keeper();
	t.element.storage = { save: async () => undefined, ...recovery };
	expect(await t.recover.saveNow()).toBe(true);
	return recovery.writeRecovery.mock.calls[0]![0].bytes;
}

const WRITES: [string, (t: Opened) => Promise<Uint8Array>][] = [
	['Save', stored],
	['a downloaded Save', downloaded],
	['saveDrawing() of the host', async (t) => (await t.element.saveDrawing()).bytes],
	['a version for live changes', async (t) => (await t.live.exportDrawing()).bytes],
	['the recovery copy', recovered],
];

it.each(WRITES)('%s waits for a macro that runs', async (_name, write) => {
	const t = await halfWay();
	expect(await texts(await endsAfter(t.macro, () => write(t)))).toEqual(DONE);
});

it.each([
	['Save', stored],
	['a downloaded Save', downloaded],
])('is saved after %s, which contains what the macro wrote', async (_name, save) => {
	const t = await halfWay();
	expect(t.controller.state.edit.dirty).toBe(true);
	await endsAfter(t.macro, () => save(t));
	await expect.poll(() => t.controller.state.edit.dirty).toBe(false);
});

it('gives no bytes at once while a macro runs', async () => {
	const t = await halfWay();
	expect(() => t.element.exportVsdx()).toThrow('Use saveDrawing()');
	t.macro.ok()!.click();
	await expect.poll(() => shown(t.element.document as never)).toEqual(DONE);
	await pause();
	expect(await texts(t.element.exportVsdx().bytes)).toEqual(DONE);
});

it('stores nothing when the drawing is replaced while a save waits', async () => {
	const t = await halfWay();
	const save = vi.fn(async () => undefined);
	const recovery = keeper();
	t.element.storage = { save, ...recovery };
	t.press();
	const kept = t.recover.saveNow();
	const failed = expect(t.element.saveDrawing()).rejects.toThrow('changed while saving');
	await pause();
	await t.element.load(await createVsdx(), 'Other.vsdx');
	await failed;
	expect(await kept).toBe(false);
	await pause();
	expect(save).not.toHaveBeenCalled();
	expect(recovery.writeRecovery).not.toHaveBeenCalled();
	expect(await texts((await t.element.saveDrawing()).bytes)).toEqual([]);
});

it('does not save or show other versions by itself while a macro runs', async () => {
	const t = await halfWay();
	expect(t.live.isBusy()).toBe(true);
	t.macro.ok()!.click();
	await expect.poll(() => t.live.isBusy(), SLOW).toBe(false);
});
