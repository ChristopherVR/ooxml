/** Home tab text commands on a selection of several elements, over the real actions and history. */
import { applyRibbonGalleryItem, elementBulletKind, textFontSizePtToPx } from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';

import { createInitialViewerState, createStore } from '../state';
import { createApplyToSelected } from './editor-apply-to-selected';
import { toggleTextProp } from './editor-format-mutations';
import { createGalleryActions } from './editor-gallery-actions';
import { createEditorOps } from './editor-operations';
import { createTextActions } from './editor-text-actions';

const box = (id: string, sizePt: number, extra: Record<string, unknown> = {}): PptxElement =>
	({
		id,
		type: 'text',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		text: id,
		textStyle: { fontSize: textFontSizePtToPx(sizePt) },
		textSegments: [{ text: id, style: { fontSize: textFontSizePtToPx(sizePt) } }],
		...extra,
	}) as unknown as PptxElement;

const table = {
	id: 't',
	type: 'table',
	x: 0,
	y: 0,
	width: 100,
	height: 50,
	tableData: {
		columnWidths: [1],
		rows: [{ height: 20, cells: [{ text: 'cell', style: { fontSize: 12 } }] }],
	},
} as unknown as PptxElement;

/** Title, caption, a locked box and a table, all selected. */
const elements = (): PptxElement[] => [
	box('a', 44),
	box('b', 18),
	box('locked', 10, { locks: { noMove: true } }),
	table,
];

/** Bold, and the size in points, of the text of each element as it is painted. */
const read = (list: readonly PptxElement[]): unknown[] =>
	list.map((element) => {
		if (element.type === 'table') {
			const style = element.tableData?.rows[0]?.cells[0]?.style;
			return [Boolean(style?.bold), style?.fontSize];
		}
		const style = hasTextProperties(element) ? element.textSegments?.[0]?.style : undefined;
		return [Boolean(style?.bold), Math.round((style?.fontSize ?? 0) * 0.75)];
	});

const before = [
	[false, 44],
	[false, 18],
	[false, 10],
	[false, 12],
];
const bold = [
	[true, 44],
	[true, 18],
	[false, 10],
	[true, 12],
];

/** The list kind and the text of each element. */
const lists = (list: readonly PptxElement[]): unknown[] =>
	list.map((element) =>
		hasTextProperties(element)
			? [elementBulletKind(element), element.text]
			: element.type === 'table' && element.tableData?.rows[0]?.cells[0]?.text,
	);
const plain = [['none', 'a'], ['none', 'b'], ['none', 'locked'], 'cell'];
const bulleted = [['bullet', 'a'], ['bullet', 'b'], ['none', 'locked'], 'cell'];
const upper = [['none', 'A'], ['none', 'B'], ['none', 'locked'], 'CELL'];

function setup(ids = ['a', 'b', 'locked', 't']) {
	const store = createStore({
		...createInitialViewerState(),
		slides: [{ id: 's1', rId: 'r1', slideNumber: 1, elements: elements() }],
		editable: true,
		selectedElementId: ids[0]!,
		selectedElementIds: ids,
	});
	const ops = createEditorOps({ store, getHandler: () => null, onHistoryChange: vi.fn() });
	const actions = createTextActions(store, createApplyToSelected(store, ops));
	const galleries = createGalleryActions({ store, ops });
	return { ops, actions, galleries, list: () => store.get().slides[0]!.elements };
}

it('formats every unlocked selected element, as one undo step', () => {
	const { ops, actions, list } = setup();
	actions.toggleBold();
	expect(read(list())).toEqual(bold);
	ops.undo();
	expect(read(list())).toEqual(before);
	expect(ops.canUndo()).toBe(false);
});

it('steps each size from its own, along the ladder too', () => {
	const { ops, actions, list } = setup();
	actions.changeFontSize(2);
	expect(read(list())).toEqual([
		[false, 46],
		[false, 20],
		[false, 10],
		[false, 14],
	]);
	ops.undo();
	actions.stepFontSize('increase');
	expect(read(list())).toEqual([
		[false, 48],
		[false, 20],
		[false, 10],
		[false, 14],
	]);
});

it('takes the change of a table to the boxes selected with it', () => {
	const { actions, list } = setup(['t', 'b']);
	actions.setFontSize(24);
	expect(read(list())).toEqual([
		[false, 44],
		[false, 24],
		[false, 10],
		[false, 24],
	]);
});

it('lists every unlocked selected box and changes the case of all text, one undo step each', () => {
	const { ops, actions, list } = setup();
	actions.toggleBulletList();
	expect(lists(list())).toEqual(bulleted);
	ops.undo();
	actions.changeCase('upper');
	expect(lists(list())).toEqual(upper);
	ops.undo();
	expect(lists(list())).toEqual(plain);
	expect(ops.canUndo()).toBe(false);
});

it('makes no undo step when all text has the case already', () => {
	const { ops, actions, list } = setup(['t', 'b']);
	actions.changeCase('lower');
	expect(ops.canUndo()).toBe(false);
	expect(lists(list())).toEqual(plain);
});

it('gives a pick of the Bullet library to every selected box', () => {
	const { ops, galleries, list } = setup();
	galleries.applyRibbonGalleryResult(
		applyRibbonGalleryItem('bullets', 'arrow', { element: list()[0]! })!,
	);
	expect(lists(list())).toEqual(bulleted);
	ops.undo();
	expect(ops.canUndo()).toBe(false);
});

it('formats only the text being typed', () => {
	const { actions, list } = setup(['a', 'b']);
	const caption = list()[1];
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.textContent = 'a';
	document.body.append(surface);
	actions.toggleBold();
	actions.toggleBulletList();
	actions.changeCase('upper');
	surface.remove();
	expect(list()[1]).toBe(caption);
});

it('switches a format the selection is mixed on on, not off as the primary alone would', () => {
	expect(toggleTextProp(box('a', 18, { textStyle: { bold: true } }), 'bold', true)).toMatchObject({
		textStyle: { bold: true },
	});
});
