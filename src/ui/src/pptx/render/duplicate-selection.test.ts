import type { PptxElement } from 'ooxml-core/pptx';
import { PptxHandler } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { duplicateSelection, elementsToCopy } from './duplicate-selection';
import { cloneElementsForPaste } from './element-clipboard';

const box = (id: string, x: number, more: object = {}): PptxElement =>
	({
		type: 'shape',
		shapeType: 'rect',
		id,
		name: id,
		x,
		y: 10,
		width: 50,
		height: 50,
		...more,
	}) as unknown as PptxElement;

const link = (id: string, from: string, to: string, more: object = {}): PptxElement =>
	({
		type: 'connector',
		shapeType: 'straightConnector1',
		id,
		name: id,
		x: 60,
		y: 35,
		width: 40,
		height: 0,
		shapeStyle: {
			connectorStartConnection: { shapeId: from, connectionSiteIndex: 3 },
			connectorEndConnection: { shapeId: to, connectionSiteIndex: 1 },
		},
		...more,
	}) as unknown as PptxElement;

const ends = (element: PptxElement | undefined): Array<string | undefined> =>
	element?.type === 'connector'
		? [
				element.shapeStyle?.connectorStartConnection?.shapeId,
				element.shapeStyle?.connectorEndConnection?.shapeId,
			]
		: [];

describe('duplicateSelection', () => {
	it('joins a copied connector to the copies of its shapes, whatever names them', () => {
		const elements = [
			box('a', 10, { shapeId: '2' }),
			box('b', 100, { shapeId: '3' }),
			// One end by the id in the file, the other by the id of the editor.
			link('line', '2', 'b', { shapeId: '4' }),
		];
		const before = structuredClone(elements);
		const { copies, ids } = duplicateSelection(elements, ['line', 'a', 'b']);
		expect(copies.map(({ name }) => name)).toStrictEqual(['a', 'b', 'line']);
		expect(ids).toStrictEqual([copies[2].id, copies[0].id, copies[1].id]);
		expect(ends(copies[2])).toStrictEqual([copies[0].id, copies[1].id]);
		expect(copies.map(({ x, y }) => [x, y])).toStrictEqual([
			[30, 30],
			[120, 30],
			[80, 55],
		]);
		for (const copy of copies) expect(copy).not.toHaveProperty('shapeId');
		expect(elements).toStrictEqual(before);
	});

	it('leaves the end of a connector on a shape that is not copied', () => {
		const elements = [box('a', 10), box('b', 100), link('line', 'a', 'b')];
		const { copies } = duplicateSelection(elements, ['a', 'line']);
		expect(ends(copies[1])).toStrictEqual([copies[0].id, 'b']);
	});

	it('joins a connector to the member of a group that was copied with it', () => {
		const group = {
			...box('g', 0),
			type: 'group',
			children: [box('inside', 0)],
		} as unknown as PptxElement;
		const { copies } = duplicateSelection([group, link('line', 'inside', 'g')], ['g', 'line']);
		const [copy] = copies;
		const member = copy.type === 'group' ? copy.children[0] : undefined;
		expect(member?.id).not.toBe('inside');
		expect(ends(copies[1])).toStrictEqual([member?.id, copy.id]);
	});

	it('copies a selected member of a group out of it, where it is shown', () => {
		const group = {
			...box('g', 200),
			type: 'group',
			children: [box('inside', 5)],
		} as unknown as PptxElement;
		const { copies, ids } = duplicateSelection([group], ['inside']);
		expect(copies).toHaveLength(1);
		expect(copies[0]).toMatchObject({ id: ids[0], name: 'inside', x: 225, y: 40 });
	});

	it('keeps a copy on the layer of its original, and leaves out what is not there', () => {
		const elements = [box('layout-logo', 10), box('a', 100)];
		const { copies, ids } = duplicateSelection(elements, ['a', 'gone', 'layout-logo', 'a']);
		expect(ids).toHaveLength(2);
		expect(copies[0].id).toMatch(/^layout-/u);
		expect(copies[1].id).not.toMatch(/^layout-|^master-/u);
		expect(duplicateSelection(elements, [])).toStrictEqual({ copies: [], ids: [] });
	});

	it('keeps a copy of a member of a master group, and all inside it, on the master', () => {
		const inner = { ...box('inner', 0), type: 'group', children: [box('leaf', 0)] };
		const outer = { ...box('master-group', 10), type: 'group', children: [inner] };
		const { copies } = duplicateSelection([outer as unknown as PptxElement], ['inner']);
		const copy = copies[0] as unknown as typeof inner;
		expect([copy.id, copy.children[0].id]).toEqual(
			Array(2).fill(expect.stringMatching(/^master-/u)),
		);
	});

	it('is saved with the copied connector on the copied shapes', async () => {
		const { handler, data, createSlide } = await PptxHandler.createBlank();
		const slide = createSlide('Blank').build();
		slide.elements = [box('a', 10), box('b', 100), link('line', 'a', 'b')];
		data.slides.push(slide);
		const reader = new PptxHandler();
		try {
			const open = async (bytes: Uint8Array) =>
				reader.load(Uint8Array.from(bytes).buffer as ArrayBuffer);
			const loaded = await open(await handler.save(data.slides));
			const [first] = loaded.slides;
			const { copies } = duplicateSelection(
				first.elements,
				first.elements.map(({ id }) => id),
			);
			const edited = { ...first, elements: [...first.elements, ...copies], isDirty: true };
			const { elements } = (await open(await reader.save([edited]))).slides[0];
			expect(elements.map(({ name }) => name)).toStrictEqual(['a', 'b', 'line', 'a', 'b', 'line']);
			expect(ends(elements[2])).toStrictEqual([elements[0].shapeId, elements[1].shapeId]);
			expect(ends(elements[5])).toStrictEqual([elements[3].shapeId, elements[4].shapeId]);
			expect(new Set(elements.map(({ shapeId }) => shapeId)).size).toBe(6);
		} finally {
			handler.dispose();
			reader.dispose();
		}
	});
});

describe('elementsToCopy', () => {
	it('gives the selection in paint order, and a member of a group as it is shown', () => {
		const inner = box('inner', 5);
		const elements = [
			box('a', 10),
			{ ...box('g', 100), type: 'group', children: [inner] } as unknown as PptxElement,
			box('b', 0),
		];
		const copied = elementsToCopy(elements, ['b', 'inner', 'gone', 'b']);
		expect(copied.map(({ id }) => id)).toStrictEqual(['inner', 'b']);
		expect(copied[0].x).toBe(105);
	});
});

describe('cloneElementsForPaste', () => {
	it('joins a pasted connector to the shapes pasted with it', () => {
		const pasted = cloneElementsForPaste([box('a', 10), link('line', 'a', 'b')]);
		expect(ends(pasted[1])).toStrictEqual([pasted[0].id, 'b']);
	});
});
