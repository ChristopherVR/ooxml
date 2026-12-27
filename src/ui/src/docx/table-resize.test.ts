// @vitest-environment jsdom
// Dragged column and row borders written into the document: attributes only, one undo step, one
// tracked change, saved for merged and nested tables too.
import JSZip from 'jszip';
import { loadWordTableTools } from 'ooxml-core/docx/ui';
import { undo } from 'prosemirror-history';
import type { Node } from 'prosemirror-model';
import { ReplaceStep } from 'prosemirror-transform';
import { TextSelection, type Transaction } from 'prosemirror-state';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { docx } from '../../../core/docx/test-support/compare-docs';
import type { EditorCore } from './editor-core';
import { DocxEditorElement, registerDocxEditor } from './index';
import { dragMode } from './table-resize';
import {
	applyColumnMove,
	applyRowHeight,
	presentTable,
	tableResizeReason,
	type TableAt,
} from './table-resize-edit';

registerDocxEditor();

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const tc = (width: number, content: string, props = '') =>
	`<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${props}</w:tcPr>${content}</w:tc>`;
const tbl = (grid: number[], rows: string[]) =>
	`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${grid
		.map((width) => `<w:gridCol w:w="${width}"/>`)
		.join('')}</w:tblGrid>${rows.map((row) => `<w:tr>${row}</w:tr>`).join('')}</w:tbl>`;
const TABLES = {
	plain: tbl(
		[2000, 3000],
		[tc(2000, p('A')) + tc(3000, p('B')), tc(2000, p('C')) + tc(3000, p('D'))],
	),
	merged: tbl(
		[2000, 1000, 2000],
		[
			tc(3000, p('A'), '<w:gridSpan w:val="2"/>') + tc(2000, p('B'), '<w:vMerge w:val="restart"/>'),
			tc(2000, p('C')) + tc(1000, p('D')) + tc(2000, '<w:p/>', '<w:vMerge/>'),
		],
	),
	shares: tbl(
		[2000, 3000],
		[
			tc(2000, p('A')) + tc(3000, p('B'), '<w:vMerge w:val="restart"/>'),
			tc(2000, p('C')) + tc(3000, '<w:p/>', '<w:vMerge/>'),
		],
	).replaceAll(/(?<=<w:tcW [^>]*)w:type="dxa"/g, 'w:type="pct"'),
	nested: tbl(
		[5000],
		[tc(5000, tbl([1000, 1500], [tc(1000, p('A')) + tc(1500, p('B'))]) + p('C'))],
	),
};

async function open(kind: keyof typeof TABLES) {
	const element = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(element);
	await element.load(await docx(p('Before') + TABLES[kind] + p('After')));
	const core = (element as unknown as { core: EditorCore }).core;
	const at = (): TableAt => {
		let found: TableAt | undefined;
		core.view!.state.doc.descendants((table, tablePos, parent) => {
			if (table.type.name !== 'table') return;
			// The innermost one.
			found = { table, tablePos, nested: parent?.type.name === 'tableCell' };
		});
		return found!;
	};
	return { element, core, at, tools: await loadWordTableTools() };
}
const saved = async (element: DocxEditorElement) =>
	(await JSZip.loadAsync(await element.saveBytes())).file('word/document.xml')!.async('string');
const widths = (xml: string) =>
	[...xml.matchAll(/<w:tcW [^>]*w:w="(\d+)"/g)].map((m) => Number(m[1]));
const gridOf = (table: Node) => JSON.parse(String(table.attrs.grid)) as number[];

afterEach(() => document.body.replaceChildren());

describe('a dragged column border', () => {
	it('changes only attributes, in one undo step', async () => {
		const { core, at, tools } = await open('plain');
		const { view } = core;
		const steps: Transaction['steps'][number][] = [];
		const apply = vi.spyOn(core, 'applyTransaction').mockImplementation((tr) => {
			steps.push(...tr.steps);
			view!.updateState(view!.state.apply(tr));
		});
		expect(
			applyColumnMove(core, tools, at(), { edge: 1, deltaTwips: 500, mode: 'neighbour' }),
		).toBe(true);
		apply.mockRestore();
		expect(steps.some((step) => step instanceof ReplaceStep)).toBe(false);
		expect(gridOf(at().table)).toEqual([2500, 2500]);
		expect(at().table.child(1).child(0).attrs.widthTwips).toBe(2500);
		undo(view!.state, view!.dispatch);
		expect(gridOf(at().table)).toEqual([2000, 3000]);
		expect(at().table.child(1).child(0).attrs.widthTwips).toBe(2000);
	});

	it('saves the widths of a merged table', async () => {
		const { element, core, at, tools } = await open('merged');
		applyColumnMove(core, tools, at(), { edge: 2, deltaTwips: 300, mode: 'neighbour' });
		const xml = await saved(element);
		expect(widths(xml)).toEqual([3300, 1700, 2000, 1300, 1700]);
		expect(xml).toContain('<w:gridSpan w:val="2"/>');
	});

	it('spans other columns after passing another border, unless changes are tracked', async () => {
		const spansOf = (table: Node) =>
			table.children.map((row) => row.children.map((cell) => cell.attrs.colspan as number));
		const move = { edge: 1, deltaTwips: 1500, mode: 'neighbour' } as const;
		const free = await open('merged');
		applyColumnMove(free.core, free.tools, free.at(), move);
		// The border of the cell below stops at its own neighbour's narrowest width.
		expect(spansOf(free.at().table)).toEqual([
			[2, 1],
			[1, 1],
		]);
		const tracked = await open('merged');
		const { view } = tracked.core;
		view!.dispatch(view!.state.tr.setDocAttribute('trackChanges', true));
		applyColumnMove(tracked.core, tracked.tools, tracked.at(), {
			edge: 2,
			deltaTwips: 400,
			mode: 'table',
		});
		expect(spansOf(tracked.at().table)).toEqual([
			[2, 1],
			[1, 1],
		]);
		expect(tracked.at().table.attrs.propertyRevision).toBeTruthy();
	});

	it('saves the widths of a table in a cell and leaves the one around it alone', async () => {
		const { element, core, at, tools } = await open('nested');
		applyColumnMove(core, tools, at(), { edge: 1, deltaTwips: 200, mode: 'table' });
		const xml = await saved(element);
		expect(widths(xml)).toEqual([5000, 1200, 1500]);
	});

	it('saves the shares of the cells again when it is undone', async () => {
		const { element, core, at, tools } = await open('shares');
		applyColumnMove(core, tools, at(), { edge: 1, deltaTwips: 300, mode: 'neighbour' });
		expect(await saved(element)).not.toContain('w:type="pct"');
		undo(core.view!.state, core.view!.dispatch);
		const xml = await saved(element);
		expect(xml.match(/<w:tcW [^>]*w:type="pct"/g)).toHaveLength(4);
		expect(widths(xml)).toEqual([2000, 3000, 2000, 3000]);
	});

	it('moves in a table pasted into a cell of a table with merged cells', async () => {
		const { element, core, at, tools } = await open('merged');
		const { view } = core;
		let end = 0;
		view!.state.doc.descendants((node, pos) => {
			if (node.text === 'A') end = pos + 1;
		});
		view!.dispatch(view!.state.tr.setSelection(TextSelection.create(view!.state.doc, end)));
		view!.pasteHTML(
			'<table width=200><tr><td>1</td><td>2</td></tr></table>',
			new Event('paste') as ClipboardEvent,
		);
		expect(at().nested).toBe(true);
		const [first] = gridOf(at().table);
		const drag = { edge: 1, deltaTwips: 200, mode: 'neighbour' } as const;
		expect(applyColumnMove(core, tools, at(), drag)).toBe(true);
		expect(gridOf(at().table)[0]).toBe(first! + 200);
		expect(await saved(element)).toContain(`<w:gridCol w:w="${first! + 200}"/>`);
	});

	it('goes on in a table that someone types in or before meanwhile', async () => {
		const { core, at, tools } = await open('plain');
		const { view } = core;
		const pressed = at();
		view!.dispatch(view!.state.tr.insertText('typed ', 1));
		const now = presentTable(view!.state.doc, pressed)!;
		expect(now.tablePos).toBe(pressed.tablePos + 6);
		applyColumnMove(core, tools, now, { edge: 1, deltaTwips: 500, mode: 'neighbour' });
		expect(gridOf(at().table)).toEqual([2500, 2500]);
		// Not in one whose columns are others now.
		expect(presentTable(view!.state.doc, pressed)).toBeUndefined();
	});

	it('moves the indent with the left edge', async () => {
		const { element, core, at, tools } = await open('merged');
		applyColumnMove(core, tools, at(), { edge: 0, deltaTwips: 400, mode: 'neighbour' });
		expect(await saved(element)).toMatch(/<w:tblInd [^>]*w:w="400"/);
	});
});

it('gives a row of a merged table a minimum height', async () => {
	const { element, core, at, tools } = await open('merged');
	expect(applyRowHeight(core, tools, at(), 1, 700)).toBe(true);
	expect(await saved(element)).toMatch(/<w:trHeight [^>]*w:val="700"/);
});

it('says why borders stay where they are', async () => {
	const { core, at } = await open('merged');
	const { table } = at();
	expect(tableResizeReason(core, table)).toBeUndefined();
	vi.spyOn(core.collab, 'active', 'get').mockReturnValue(true);
	expect(tableResizeReason(core, table)).toBe('tableTab.shared');
	core.model = { ...core.model, protection: { edit: 'readOnly', enforced: true } };
	expect(tableResizeReason(core, table)).toBe('tableTab.resizeLocked');
	core.model = { ...core.model, protection: { edit: 'trackedChanges', enforced: true } };
	expect(tableResizeReason(core, table)).toBe('tableTab.shared');
});

it('reads what a drag does from the keys held', () => {
	const keys = { shiftKey: false, ctrlKey: false, metaKey: false };
	expect(dragMode(keys)).toBe('neighbour');
	expect(dragMode({ ...keys, shiftKey: true })).toBe('table');
	expect(dragMode({ ...keys, ctrlKey: true })).toBe('proportional');
	expect(dragMode({ ...keys, metaKey: true, shiftKey: true })).toBe('even');
});
