// Test-only: Visio viewers with drawings that others change, with the clock held.
import { afterEach, beforeEach, vi } from 'vitest';
import { createVsdx, editVsdx, parseVsdx, type VisioEdit } from 'ooxml-core/visio';
import { mountViewer } from '../binding';

const realTimeout = setTimeout;
/** Lets `ms` go by quickly; the work that is started meanwhile takes the time it takes. */
export async function pause(ms: number): Promise<void> {
	for (let gone = 0; gone < ms; gone += 100) {
		await vi.advanceTimersByTimeAsync(100);
		await new Promise((resolve) => realTimeout(resolve, 5));
	}
}
export async function until(check: () => unknown): Promise<void> {
	for (let tries = 0; ; tries++) {
		try {
			await check();
			return;
		} catch (error) {
			if (tries > 800) throw error;
			await pause(100);
		}
	}
}
export const box = (shapeId: string, text: string, x = 2, pageId = '0'): VisioEdit => ({
	type: 'create-rectangle',
	pageId,
	shapeId,
	x,
	y: Number(shapeId),
	width: 1,
	height: 1,
	text,
});
export const write = (shapeId: string, text: string): VisioEdit => ({
	type: 'replace-plain-text',
	pageId: '0',
	shapeId,
	text,
});
export const move = (shapeId: string, x: number): VisioEdit => ({
	type: 'move-shape',
	pageId: '0',
	shapeId,
	x,
	y: 3,
});
export const remove = (shapeId: string): VisioEdit => ({ type: 'delete-shape', pageId: '0', shapeId });
export const page = (name: string): VisioEdit => ({
	type: 'insert-page',
	pageId: '1',
	afterPageId: '0',
	name,
});
export type Shapes = { shapes: { id: string; text?: { plainText: string } }[] };
export const shown = (document: unknown) =>
	(document as { pages: Shapes[] }).pages[0]!.shapes.map(({ text }) => text?.plainText);
export const pagesIn = ({ pages }: Awaited<ReturnType<typeof parseVsdx>>) =>
	pages.map(({ name, shapes }) => `${name}: ${shapes.map((s) => s.text.plainText.trim()).join()}`);
export const texts = async (bytes: Uint8Array) => shown(await parseVsdx(bytes));
export const change = async (bytes: Uint8Array, ...edits: VisioEdit[]) =>
	(await editVsdx(bytes, edits)).bytes;

/** What the element makes by itself is parsed and edited here: the test has no workers. */
export function mount() {
	const viewer = mountViewer(document.body.appendChild(document.createElement('div')));
	vi.spyOn(viewer.controller, 'parser').mockImplementation(parseVsdx);
	type Edit = (bytes: Uint8Array, commands: Parameters<typeof editVsdx>[1]) => Promise<unknown>;
	vi.spyOn(viewer.controller as unknown as { editor: Edit }, 'editor').mockImplementation(
		async (bytes, commands) => {
			const result = await editVsdx(bytes, commands);
			return { ...result, document: await parseVsdx(result.bytes) };
		},
	);
	return viewer;
}

/** Time goes by only with `pause` and `until`; every viewer goes after its test. */
export function holdClock(): void {
	beforeEach(() => {
		vi.useFakeTimers({ toFake: ['setTimeout', 'clearTimeout', 'Date'] });
		vi.spyOn(HTMLAnchorElement.prototype, 'click').mockImplementation(() => {});
	});
	afterEach(() => {
		for (const element of document.querySelectorAll('visio-viewer')) element.destroy();
		document.body.replaceChildren();
		vi.restoreAllMocks();
		vi.useRealTimers();
	});
}
