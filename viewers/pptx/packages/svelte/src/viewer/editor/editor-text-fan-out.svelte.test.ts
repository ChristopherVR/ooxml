/** Home tab text commands on a selection of several elements, over the real editor and its history. */
import {
	applyRibbonGalleryItem,
	elementBulletKind,
	planGalleryFanOut,
	textFontSizePtToPx,
} from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement } from 'pptx-viewer-core';
import { expect, it } from 'vitest';

import { adjustFontSizePatch, toggleTextFlagPatch } from './editor-format-mutations';
import { toggleListTypePatch } from './editor-paragraph-mutations';
import { EditorState } from './editor-state.svelte';
import { tableTextChangeCasePatch, tableTextFormatPatch } from './editor-table-text-format';
import { changeCasePatch } from './editor-text-extra-mutations';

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
	const editor = new EditorState({ getCurrent: () => 0, getHandler: () => null });
	editor.editable = true;
	editor.setSlides([{ id: 's1', rId: 'r1', slideNumber: 1, elements: elements() }]);
	// The element selected last is the primary one here.
	editor.selection.setAll([...ids].reverse());
	const list = () => editor.slides[0]!.elements;
	return { editor, now: () => read(list()), listed: () => lists(list()) };
}

it('formats every unlocked selected element, as one undo step', () => {
	const { editor, now } = setup();
	editor.patchSelectedText((current) => toggleTextFlagPatch(current, 'bold'));
	expect(now()).toEqual(bold);
	editor.undo();
	expect(now()).toEqual(before);
});

it('steps each size from its own', () => {
	const { editor, now } = setup();
	editor.patchSelectedText((current) => adjustFontSizePatch(current, 2));
	expect(now()).toEqual([
		[false, 46],
		[false, 20],
		[false, 10],
		[false, 14],
	]);
});

it('takes the change of a table to the boxes selected with it', () => {
	const { editor, now } = setup(['t', 'b']);
	editor.patchSelectedText(
		(current) => tableTextFormatPatch(editor, current, () => ({ fontSize: 24 })) ?? {},
	);
	expect(now()).toEqual([
		[false, 44],
		[false, 24],
		[false, 10],
		[false, 24],
	]);
});

it('lists every unlocked selected box and changes the case of all text, one undo step each', () => {
	const { editor, listed } = setup();
	editor.patchSelectedText((current) => toggleListTypePatch(current, 'bullet'));
	expect(listed()).toEqual(bulleted);
	editor.undo();
	editor.patchSelectedText((current) => changeCasePatch(current, 'upper'));
	expect(listed()).toEqual(upper);
	editor.undo();
	expect(listed()).toEqual(plain);
	const cells = setup(['t', 'b']);
	cells.editor.patchSelectedText(
		(current) => tableTextChangeCasePatch(cells.editor, current, 'upper') ?? {},
	);
	expect(cells.listed()).toEqual([['none', 'a'], ['none', 'B'], ['none', 'locked'], 'CELL']);
});

it('gives a pick of the Bullet library to every selected box', () => {
	const { editor, listed } = setup();
	const element = editor.selectedElement!;
	const pick = applyRibbonGalleryItem('bullets', 'arrow', { element });
	const { patch } = pick as { patch: Partial<PptxElement> };
	editor.applyFormatPatch(element.id, patch, planGalleryFanOut);
	expect(listed()).toEqual(bulleted);
});

it('formats only the text being typed', () => {
	const { editor } = setup(['a', 'b']);
	const caption = () => editor.slides[0]!.elements[1];
	const untouched = caption();
	const surface = document.createElement('div');
	surface.setAttribute('data-inline-editor', '');
	surface.textContent = 'a';
	document.body.append(surface);
	editor.patchSelectedText((current) => toggleTextFlagPatch(current, 'bold'));
	editor.patchSelectedText((current) => toggleListTypePatch(current, 'bullet'));
	editor.patchSelectedText((current) => changeCasePatch(current, 'upper'));
	surface.remove();
	expect(caption()).toBe(untouched);
});
