// @vitest-environment jsdom
// A column width typed on the Table Layout tab, or columns distributed there: the other columns
// keep the widths they are drawn with, whatever the saved grid says.
import { loadWordTableTools } from 'ooxml-core/docx/ui';
import { TextSelection } from 'prosemirror-state';
import { afterEach, expect, it, vi } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import type { EditorCore } from './editor-core';
import { DocxEditorElement, registerDocxEditor } from './index';
import { columnsDrawnAt } from './table-resize-hit';
import { runTableTabAction } from './table-tab-actions';
import { tableTabContext } from './table-tab-context';
import { selectTableParts } from './table-tab-edits';

registerDocxEditor();

/** A 100% table as Word 16 draws it in a text column of 6.5 inches, and the grid it was saved with. */
const DRAWN = [2380, 1263, 3283, 2454];
const STORED = [1320, 700, 1820, 1360];
const PX = 1 / 15;

const cell = (text: string, index: number) =>
	`<w:tc><w:tcPr><w:tcW w:w="${STORED[index]}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (name: string) =>
	`<w:tr>${STORED.map((_, index) => cell(name + index, index)).join('')}</w:tr>`;
const TABLE = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="pct"/></w:tblPr><w:tblGrid>${STORED.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>${row('a')}${row('b')}</w:tbl><w:p/>`;

/** The box of the column `index` as it is drawn. */
const boxOf = (index: number) => {
	const left = DRAWN.slice(0, index).reduce((sum, width) => sum + width, 0) * PX;
	return new DOMRect(left, 0, DRAWN[index]! * PX, 20);
};

async function open() {
	const element = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(element);
	await element.load(await docx(TABLE));
	const core = (element as unknown as { core: EditorCore }).core;
	const view = core.view!;
	vi.spyOn(HTMLTableCellElement.prototype, 'getBoundingClientRect').mockImplementation(function (
		this: HTMLTableCellElement,
	) {
		return boxOf(this.cellIndex);
	});
	let inside = 0;
	view.state.doc.descendants((node, pos) => {
		if (node.textContent === 'a1' && node.type.name === 'paragraph') inside = pos + 1;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, inside)));
	const table = () => view.state.doc.firstChild!;
	const grid = () => JSON.parse(String(table().attrs.grid)) as number[];
	return { core, view, table, grid, tools: await loadWordTableTools() };
}

afterEach(() => {
	vi.restoreAllMocks();
	document.body.replaceChildren();
});

it('types a width for one column of a percentage table and keeps the others', async () => {
	const { core, table, grid, tools } = await open();
	core.pages.setViewMode('draft');
	runTableTabAction(
		core,
		{ type: 'tableTab', key: 'size', dimension: 'width', value: 1280 / 1440 },
		tools,
	);
	// Word 16, `Column.Width = 64`.
	expect(grid()).toEqual([2380, 1280, 3283, 2454]);
	expect(
		table()
			.child(1)
			.children.map((item) => item.attrs.widthTwips),
	).toEqual(grid());
});

it('shares the drawn width of the columns evenly', async () => {
	const { core, view, grid, tools } = await open();
	core.pages.setViewMode('draft');
	selectTableParts(view, tableTabContext(view.state)!, 'row');
	runTableTabAction(core, { type: 'tableTab', key: 'distributeColumns' }, tools);
	expect(grid()).toEqual([2345, 2345, 2345, 2345]);
});

it('reads the columns from the pages in Print Layout', async () => {
	const { view } = await open();
	const pages = document.createElement('div');
	const ids = view.state.doc.firstChild!.firstChild!.children.map(
		(item) => item.firstChild!.attrs.id as string,
	);
	const drawn = document.createElement('div');
	drawn.className = 'dve-print-table';
	for (const [index, id] of ids.entries()) {
		const box = document.createElement('div');
		box.className = 'dve-print-cell';
		box.dataset.tableCellParagraph = id;
		box.getBoundingClientRect = () => boxOf(index);
		drawn.append(box);
	}
	pages.append(drawn);
	document.body.append(pages);
	expect(columnsDrawnAt(view, 0, pages)).toEqual(DRAWN);
	expect(columnsDrawnAt(view, 0, document.createElement('div'))).toBeUndefined();
});
