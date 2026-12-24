import type { PptxElement, TablePptxElement, TextStyle } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { formatEditPatch, planFormatFanOut } from './format-fan-out';
import { inspectorFieldPatch, resolveInspectorSections } from './inspector-field-model';
import { selectionTarget } from './mixed-target';
import {
	tableParagraphPatch,
	tableParagraphSections,
	tableParagraphTarget,
} from './table-text-fields';

const box = { x: 0, y: 0, width: 100, height: 50 };
type Cell = { text: string; paragraphs?: TextStyle[]; hMerge?: boolean };

function table(cells: Cell[], id = 't'): TablePptxElement {
	return {
		...box,
		id,
		type: 'table',
		tableData: { columnWidths: cells.map(() => 1 / cells.length), rows: [{ cells }] },
	} as unknown as TablePptxElement;
}

const layouts = (patch: Partial<PptxElement>) =>
	(patch as TablePptxElement).tableData!.rows[0]!.cells.map((cell) => cell.paragraphs);
const SECOND = [{ row: 0, col: 1 }];

/** What the pane does when `value` is typed in `field`. */
function typed(
	element: TablePptxElement,
	cells: typeof SECOND | undefined,
	field: string,
	value: number | boolean,
) {
	const change = inspectorFieldPatch(
		tableParagraphSections(cells),
		'tableParagraphSpacing',
		field,
		tableParagraphTarget(element, cells),
		value,
	)!;
	return tableParagraphPatch(element, cells, change);
}
const shown = (element: TablePptxElement, cells?: typeof SECOND) =>
	resolveInspectorSections(tableParagraphSections(cells), tableParagraphTarget(element, cells))[0]!;

describe('spacing and indents of a table', () => {
	it('changes the selected cells only, and says so', () => {
		const element = table([{ text: 'a' }, { text: 'b\nc' }]);
		expect(shown(element, SECOND).labelKey).toBe('pptx.formatPane.selectedCells');
		expect(layouts(typed(element, SECOND, 'spaceBefore', 6))).toEqual([
			undefined,
			[{ paragraphSpacingBefore: 8 }, { paragraphSpacingBefore: 8 }],
		]);
	});

	it('changes every cell while none is selected', () => {
		const element = table([{ text: 'a' }, { text: 'b' }]);
		expect(shown(element).labelKey).toBeUndefined();
		expect(layouts(typed(element, undefined, 'marginLeft', 9))).toEqual([
			[{ paragraphMarginLeft: 12 }],
			[{ paragraphMarginLeft: 12 }],
		]);
		expect(layouts(typed(element, [], 'lineSpacing', 1.5))).toEqual([
			[{ lineSpacing: 1.5 }],
			[{ lineSpacing: 1.5 }],
		]);
	});

	it('replaces a multiple by an exact line spacing', () => {
		const element = table([{ text: 'a', paragraphs: [{ lineSpacing: 2 }] }]);
		expect(layouts(typed(element, undefined, 'lineSpacingExact', 20))).toEqual([
			[{ lineSpacingExactPt: 20 }],
		]);
	});

	it('is empty where the cells disagree, and an empty or merged cell has no say', () => {
		const element = table([
			{ text: 'a', paragraphs: [{ paragraphSpacingAfter: 8 }] },
			{ text: 'b', paragraphs: [{ paragraphSpacingAfter: 16 }] },
			{ text: '' },
			{ text: 'x', hMerge: true },
		]);
		const field = (cells?: typeof SECOND) =>
			shown(element, cells).fields.find((item) => item.id === 'spaceAfter')!;
		expect(field()).toMatchObject({ mixed: true, value: '' });
		expect(field(SECOND)).toMatchObject({ value: 12 });
		expect(field([{ row: 0, col: 0 }, ...[2, 3].map((col) => ({ row: 0, col }))])).toMatchObject({
			value: 6,
		});
	});

	it('reaches the text boxes and tables selected with it, and compares with them', () => {
		const element = table([{ text: 'a' }]);
		const other = table([{ text: 'b' }], 'u');
		const text = {
			...box,
			id: 's',
			type: 'text',
			text: 'c',
			textStyle: { paragraphIndent: 16 },
		} as unknown as PptxElement;
		const patch = typed(element, undefined, 'indent', 3);
		const plan = planFormatFanOut(element, patch, [element, other, text]);
		expect(plan.map((entry) => entry.id)).toEqual(['u', 's']);
		expect(layouts(plan[0]!.patch)).toEqual([[{ paragraphIndent: 4 }]]);
		expect(plan[1]!.patch).toMatchObject({ textStyle: { paragraphIndent: 4 } });
		const target = selectionTarget(tableParagraphTarget(element), [element, text], (item) =>
			tableParagraphTarget(item),
		);
		const indent = resolveInspectorSections(tableParagraphSections(undefined), target)[0]!;
		expect(indent.fields.find((field) => field.id === 'indent')).toMatchObject({ mixed: true });
	});

	it('switches the direction of the selected cells, and of a table selected with a text box', () => {
		const element = table([{ text: 'a' }, { text: 'b' }]);
		const patch = typed(element, SECOND, 'rtl', true);
		expect(layouts(patch)).toEqual([undefined, [{ rtl: true }]]);
		const next = { ...element, ...patch } as TablePptxElement;
		const field = (cells?: typeof SECOND) =>
			shown(next, cells).fields.find((item) => item.testId === 'table-paragraph-rtl')!;
		expect(field()).toMatchObject({ kind: 'toggle', mixed: true });
		expect(field(SECOND)).toMatchObject({ value: true });
		expect(field(SECOND).mixed).toBeFalsy();
		expect(layouts(typed(next, undefined, 'rtl', false))).toEqual([
			[{ rtl: false }],
			[{ rtl: false }],
		]);

		const text = {
			...box,
			id: 's',
			type: 'text',
			text: 'c',
			textStyle: {},
		} as unknown as PptxElement;
		const change = formatEditPatch(text, { textStyle: { rtl: true } });
		const plan = planFormatFanOut(text, change, [text, element]);
		expect(layouts(plan[0]!.patch)).toEqual([[{ rtl: true }], [{ rtl: true }]]);
	});
});
