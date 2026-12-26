/** Home tab text commands on a selection of several elements, over the real editor and its history. */
import { elementBulletKind, planGalleryFanOut, textFontSizePtToPx } from 'ooxml-ui/pptx';
import { applyRibbonGalleryItem } from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement } from 'pptx-viewer-core';
import { expect, it } from 'vitest';

import { EditorStateService } from './editor-state.service';
import { tableFontRequestPatch } from './ribbon-font-table';
import {
	patchTextStyle,
	transformSelectedTextCase,
	updateTextSelection,
} from './ribbon-text-helpers';
import { stepSelectionFontSize } from './viewer-keyboard-text-commands';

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
	const editor = new EditorStateService();
	editor.setSlides([{ id: 's1', rId: 'r1', slideNumber: 1, elements: elements() }]);
	editor.selectedIds.set(ids);
	const list = () => editor.slides()[0]!.elements;
	return { editor, list, primary: () => list().find((el) => el.id === ids[0])! };
}

it('formats every unlocked selected element, as one undo step', () => {
	const { editor, list, primary } = setup();
	patchTextStyle(editor, 0, primary(), { bold: true });
	expect(read(list())).toEqual(bold);
	editor.undo();
	expect(read(list())).toEqual(before);
	expect(editor.canUndo()).toBe(false);
});

it('steps each size from its own', () => {
	const { editor, list, primary } = setup();
	stepSelectionFontSize(editor, 0, primary(), 'increase', null);
	expect(read(list())).toEqual([
		[false, 48],
		[false, 20],
		[false, 10],
		[false, 14],
	]);
});

it('takes the change of a table to the boxes selected with it', () => {
	const { editor, list, primary } = setup(['t', 'b']);
	const patch = tableFontRequestPatch(primary(), null, 'home.font.fontSize', 24)!;
	updateTextSelection(editor, 0, primary(), patch);
	expect(read(list())).toEqual([
		[false, 44],
		[false, 24],
		[false, 10],
		[false, 24],
	]);
});

it('lists every unlocked selected box and changes the case of all text, one undo step each', () => {
	const { editor, list, primary } = setup();
	patchTextStyle(editor, 0, primary(), { listType: 'bullet' });
	expect(lists(list())).toEqual(bulleted);
	editor.undo();
	// An undo clears the selection.
	editor.selectedIds.set(['a', 'b', 'locked', 't']);
	transformSelectedTextCase(editor, 0, primary(), 'upper');
	expect(lists(list())).toEqual(upper);
	editor.undo();
	expect(lists(list())).toEqual(plain);
	expect(editor.canUndo()).toBe(false);
});

it('takes a pick of the Bullet library, and the case of table cells, to the rest', () => {
	const { editor, list, primary } = setup();
	const pick = applyRibbonGalleryItem('bullets', 'arrow', { element: primary() });
	const { patch } = pick as { patch: Partial<PptxElement> };
	updateTextSelection(editor, 0, primary(), patch, planGalleryFanOut);
	expect(lists(list())).toEqual(bulleted);
	const other = setup(['t', 'b']);
	const cells = tableFontRequestPatch(other.primary(), null, 'home.font.changeCase', 'upper')!;
	updateTextSelection(other.editor, 0, other.primary(), cells);
	expect(lists(other.list())).toEqual([['none', 'a'], ['none', 'B'], ['none', 'locked'], 'CELL']);
});

it('formats only the text being typed', () => {
	const { editor, list, primary } = setup(['a', 'b']);
	const caption = list()[1];
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.textContent = 'a';
	document.body.append(surface);
	patchTextStyle(editor, 0, primary(), { bold: true });
	patchTextStyle(editor, 0, primary(), { listType: 'bullet' });
	transformSelectedTextCase(editor, 0, primary(), 'upper');
	surface.remove();
	expect(list()[1]).toEqual(caption);
});
