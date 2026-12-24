// The pages of an open drawing while others rename, replace and add pages: a merge gives some of
// them another number or name, and the links and undo steps have to mean the page that it was.
import { describe, expect, it } from 'vitest';
import { createVsdx, parseVsdx, type VisioEdit } from '../index';
import { compareDrawings } from './compare-drawings';
import { follow, pageRef, shapeRef } from './drawing-link';
import { Editor } from './test-support/live-editor';
import { type Step, apply, unnamed } from './test-support/merge-cases';
import { faultsIn } from './test-support/sound';

const add = (name: string, pageId = '1'): VisioEdit => ({
	type: 'insert-page',
	pageId,
	afterPageId: '0',
	name,
});
const rename = (name: string): VisioEdit => ({ type: 'rename-page', pageId: '1', name });
const drop: VisioEdit = { type: 'delete-page', pageId: '1' };
const box = (x: number, shapeId = '1', pageId = '1'): VisioEdit => ({
	type: 'create-rectangle',
	pageId,
	shapeId,
	x,
	y: 2,
	width: 1,
	height: 1,
});

/** Pages and shapes are not edited in one go. */
const after = (bytes: Uint8Array, ...steps: Step[]) => apply(bytes, steps);

/** The pages by number, each with its name and where its shapes are. */
async function pagesOf(bytes: Uint8Array): Promise<Record<string, string>> {
	expect(await faultsIn(bytes)).toEqual([]);
	const { pages } = await parseVsdx(bytes);
	return Object.fromEntries(
		pages.map(({ id, name, shapes }) => [
			id,
			[name, ...shapes.map((shape) => `${shape.id}@${shape.transform[4]! + 0.5}`)].join(' '),
		]),
	);
}
const shown = (editor: Editor) => pagesOf(editor.history.current.bytes);

describe('pages of an open drawing that others changed', () => {
	it('knows the own new page that got another number and name', async () => {
		const start = await createVsdx();
		const editor = new Editor(start);
		await editor.edit(add('Plan'));
		await editor.edit(box(3));
		await editor.receive(await after(start, add('Plan'), box(8)));
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Plan 1@8', 2: 'Plan.2 1@3' });
		expect(follow(editor.link, pageRef('1'))).toBe(pageRef('2'));
		expect(follow(editor.link, shapeRef('1', '1'))).toBe(shapeRef('2', '1'));

		await editor.step('undo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Plan 1@8', 2: 'Plan.2' });
		await editor.step('undo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Plan 1@8' });
		await editor.step('redo');
		await editor.step('redo');
		const pages = Object.values(await shown(editor)).sort();
		expect(pages).toEqual(['Page-1', 'Plan 1@8', 'Plan.2 1@3']);
	});

	it('follows a page that others renamed to the name of the own new one', async () => {
		const start = await after(await createVsdx(), add('Plan'));
		const editor = new Editor(start);
		await editor.edit(add('Costs', '2'));
		await editor.edit(box(3, '1', '2'));
		await editor.receive(await after(start, rename('Costs')));
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Costs', 2: 'Costs.2 1@3' });
		expect(follow(editor.link, pageRef('1'))).toBe(pageRef('1'));
		expect(follow(editor.link, shapeRef('2', '1'))).toBe(shapeRef('2', '1'));
		await editor.step('undo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Costs', 2: 'Costs.2' });
	});

	it('does not take a new page for the deleted one that had its number', async () => {
		const start = await after(await createVsdx(), add('Plan'), box(3));
		const editor = new Editor(start);
		await editor.edit(box(5, '1', '0'));
		await editor.receive(await after(start, drop, add('Costs'), box(8)));
		expect(await shown(editor)).toEqual({ 0: 'Page-1 1@5', 1: 'Costs 1@8' });
		expect(follow(editor.link, pageRef('1'))).toBeUndefined();
		expect(follow(editor.link, shapeRef('1', '1'))).toBeUndefined();
		expect(follow(editor.link, shapeRef('0', '1'))).toBe(shapeRef('0', '1'));
	});

	it('goes on with the own page that is kept beside the new one with its number', async () => {
		const start = await after(await createVsdx(), add('Plan'));
		const editor = new Editor(start);
		await editor.edit(box(3));
		await editor.edit({ type: 'move-shape', pageId: '1', shapeId: '1', x: 5, y: 4 });
		await editor.receive(await after(start, drop, add('Costs'), box(8)), 'mine');
		const ref = follow(editor.link, pageRef('1'))!;
		const id = ref.slice(2);
		const other = id === '1' ? '2' : '1';
		expect(await shown(editor)).toEqual({ 0: 'Page-1', [id]: 'Plan 1@5', [other]: 'Costs 1@8' });
		expect(follow(editor.link, shapeRef('1', '1'))).toBe(`${ref}/1`);
		await editor.step('undo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', [id]: 'Plan 1@3', [other]: 'Costs 1@8' });
		await editor.step('redo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', [id]: 'Plan 1@5', [other]: 'Costs 1@8' });
	});

	it('takes back an own new name of a page that others drew on meanwhile', async () => {
		// Without a name of its own yet, so that the universal name changes as well.
		const start = await after(await createVsdx(), add('Page-2'), unnamed('Page-2'));
		const editor = new Editor(start);
		await editor.edit(rename('Costs'));
		editor.stored = editor.history.current.bytes;
		await editor.receive(await after(editor.stored, box(8)));
		await editor.step('undo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Page-2 1@8' });
		await editor.step('redo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Costs 1@8' });
	});

	it('takes back an own new name that a merge had to change', async () => {
		const start = await after(await createVsdx(), add('Plan'), add('Next', '2'));
		const editor = new Editor(start);
		await editor.edit(rename('Costs'));
		await editor.receive(await after(start, { type: 'rename-page', pageId: '2', name: 'Costs' }));
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Costs.2', 2: 'Costs' });
		await editor.step('undo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Plan', 2: 'Costs' });
		await editor.step('redo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Costs.2', 2: 'Costs' });
	});

	it('keeps the own page that others gave another name', async () => {
		const editor = new Editor(await createVsdx());
		await editor.edit(add('Plan'));
		editor.stored = editor.history.current.bytes;
		await editor.receive(await after(editor.stored, rename('Plan 2')));
		await editor.step('undo');
		expect(await shown(editor)).toEqual({ 0: 'Page-1', 1: 'Plan 2' });
	});

	it('names the page to show when an empty one was renamed and drawn on', async () => {
		const start = await after(await createVsdx(), add('Page-2'));
		const { link } = await compareDrawings(start, await after(start, rename('Costs'), box(8)));
		expect(follow(link, pageRef('1'))).toBe(pageRef('1'));
	});
});
