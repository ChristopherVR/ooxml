// @vitest-environment happy-dom
/** Home tab text commands on a selection of several elements, over the real hooks and undo history. */
import { describeFontSizeStep, textFontSizePtToPx } from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement } from 'pptx-viewer-core';
import { act } from 'react';
import { expect, it, vi } from 'vitest';

import {
	api,
	renderHarness,
	setUpColourDragHarness,
} from '../components/inspector/colour-drag.test-support';
import { createTableStructHandlers } from './table-struct-handlers';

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

setUpColourDragHarness();

const now = () => read(['a', 'b', 'locked', 't'].map((id) => api!.element(id)));

it('formats every unlocked selected element, as one undo step', () => {
	renderHarness(elements());
	act(() => api!.select('a', ['b', 'locked', 't']));
	act(() => api!.format({ bold: true }));
	expect(now()).toEqual(bold);
	act(() => api!.undo());
	expect(now()).toEqual(before);
	expect(api!.canUndo()).toBe(false);
});

it('steps each size from its own', () => {
	renderHarness(elements());
	act(() => api!.select('a', ['b', 'locked', 't']));
	const update = { fontSize: textFontSizePtToPx(46) };
	act(() => api!.format(describeFontSizeStep(update, (pt) => pt + 2)));
	expect(now()).toEqual([
		[false, 46],
		[false, 20],
		[false, 10],
		[false, 14],
	]);
});

it('formats the selected cells of a table and the boxes selected with it in one write', () => {
	const updateElementsById = vi.fn();
	createTableStructHandlers({
		selectedElement: table,
		selectedElements: [table, box('b', 18)],
		tableEditorState: null,
		elementLookup: new Map(),
		setTableEditorState: vi.fn(),
		ops: { updateElementsById } as never,
		history: { markDirty: vi.fn() } as never,
	}).handleUpdateCellTextStyle({ fontSize: 24 });
	const entries = updateElementsById.mock.calls[0]![0] as { patch: object }[];
	const written = entries.map(({ patch }, i) => ({ ...[table, box('b', 18)][i]!, ...patch }));
	expect(read(written as PptxElement[])).toEqual([
		[false, 24],
		[false, 24],
	]);
});
