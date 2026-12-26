// @vitest-environment jsdom
import {
	createDocument,
	loadDocx,
	saveDocx,
	twips,
	type DocumentModel,
	type Table,
} from 'ooxml-core/docx';
import { loadWordTableTools } from 'ooxml-core/docx/ui';
import { history, redo, undo } from 'prosemirror-history';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { afterEach, describe, expect, it } from 'vitest';
import { docToModel, modelToDoc } from './model-adapter';
import { createTablePropertiesDialog } from './table-properties-dialog';
import { stubTextLayout } from './text-layout.fixtures';

stubTextLayout();
const views: EditorView[] = [];
afterEach(() => {
	for (const view of views.splice(0)) view.destroy();
	document.body.replaceChildren();
});

const cell = (id: string) => ({
	paragraphs: [{ type: 'paragraph' as const, id, runs: [{ text: id }] }],
});

async function setup(change: Partial<Table> = {}, body?: DocumentModel) {
	const model = createDocument();
	const table: Table = {
		type: 'table',
		id: 'table',
		structureEditable: true,
		layout: 'fixed',
		grid: [twips(2000), twips(2000)],
		rows: [
			[cell('a'), cell('b')],
			[cell('c'), cell('d')],
		],
		...change,
	};
	model.blocks = [table];
	const doc = modelToDoc(model);
	const view = new EditorView(document.body.appendChild(document.createElement('div')), {
		state: EditorState.create({
			doc,
			selection: TextSelection.create(doc, 4),
			plugins: [history()],
		}),
	});
	views.push(view);
	let current = model;
	const read = () => {
		current = docToModel(view.state.doc, current);
		return current.blocks[0] as Table;
	};
	const dialog = createTablePropertiesDialog(
		() => view,
		() => body ?? (read(), current),
		await loadWordTableTools(),
	);
	document.body.append(dialog.element);
	const input = (name: string) =>
		dialog.element.querySelector<HTMLInputElement>(`[aria-label="${name}"]`)!;
	const allow = () => input('Allow spacing between cells');
	const gap = () => input('Spacing between cells (inches)');
	const set = (control: HTMLInputElement, value: string | boolean) => {
		if (typeof value === 'boolean') control.checked = value;
		else control.value = value;
		control.dispatchEvent(new Event('input', { bubbles: true }));
		control.dispatchEvent(new Event('change', { bubbles: true }));
	};
	const ok = () =>
		[...dialog.element.querySelectorAll('button')]
			.find((button) => button.textContent === 'OK')!
			.click();
	return { view, read, dialog, allow, gap, set, ok };
}

const SPACING = { tblCellSpacing: { w: '72', type: 'dxa' } };

describe('Table Properties: Allow spacing between cells', () => {
	it('sets the gap on the table and its rows in one step that undo takes back', async () => {
		const { view, read, dialog, allow, gap, set, ok } = await setup();
		dialog.open();
		expect(allow().checked).toBe(false);
		expect(gap().disabled).toBe(true);
		set(allow(), true);
		expect(gap().value).toBe('0.02');
		set(gap(), '0.1');
		ok();
		expect(read().writtenProperties).toEqual(SPACING);
		expect(read().rowProperties).toEqual([
			{ writtenProperties: SPACING },
			{ writtenProperties: SPACING },
		]);
		expect(view.dom.querySelector('table')!.style.borderSpacing).toBe('9.6px');
		undo(view.state, view.dispatch);
		expect(read().writtenProperties).toBeUndefined();
		expect(read().rowProperties).toBeUndefined();
		expect(view.dom.querySelector('table')!.style.borderCollapse).toBe('collapse');
		redo(view.state, view.dispatch);
		expect(read().writtenProperties).toEqual(SPACING);
	});

	it('shows the gap of a table that has one, and clears it', async () => {
		const { read, dialog, allow, gap, set, ok } = await setup({ writtenProperties: SPACING });
		dialog.open();
		expect(allow().checked).toBe(true);
		expect(gap().value).toBe('0.1');
		set(allow(), false);
		ok();
		expect(read().writtenProperties).toBeUndefined();
	});

	it('changes nothing of the spacing with other properties', async () => {
		const written = { tblCellSpacing: { w: '72' }, tblCaption: { val: 'Prices' } };
		const { read, dialog, set, ok } = await setup({
			writtenProperties: written,
			rowProperties: [{ writtenProperties: { tblCellSpacing: { w: '20', type: 'dxa' } } }, {}],
		});
		dialog.open();
		set(
			dialog.element.querySelector<HTMLInputElement>(
				'[aria-label="Repeat as header row at the top of each page"]',
			)!,
			true,
		);
		ok();
		expect(read().writtenProperties).toEqual(written);
		expect(read().rowProperties![0]).toEqual({
			header: true,
			writtenProperties: { tblCellSpacing: { w: '20', type: 'dxa' } },
		});
	});

	it('sets the spacing and a row property together', async () => {
		const { read, dialog, allow, gap, set, ok } = await setup();
		dialog.open();
		set(allow(), true);
		set(gap(), '0.1');
		set(
			dialog.element.querySelector<HTMLInputElement>(
				'[aria-label="Repeat as header row at the top of each page"]',
			)!,
			true,
		);
		ok();
		expect(read().rowProperties![0]).toEqual({ header: true, writtenProperties: SPACING });
	});

	it('says why it is off for a table in a header, and shows that it has spacing', async () => {
		// A header's table is not among the blocks of the document.
		const { dialog, allow, gap } = await setup({ writtenProperties: SPACING }, createDocument());
		dialog.open();
		expect(allow().disabled).toBe(true);
		expect(allow().checked).toBe(true);
		expect(gap().disabled).toBe(true);
		const reason = dialog.element.querySelector<HTMLElement>(
			`#${allow().getAttribute('aria-describedby')}`,
		)!;
		expect(reason.hidden).toBe(false);
		expect(reason.textContent).toBe('Only for tables in the document body.');
	});

	it('refuses a gap outside its range', async () => {
		const { read, dialog, allow, gap, set, ok } = await setup();
		dialog.open();
		set(allow(), true);
		for (const wrong of ['', '-1', '23']) {
			set(gap(), wrong);
			ok();
			expect(dialog.isOpen).toBe(true);
		}
		expect(read().writtenProperties).toBeUndefined();
	});

	it('is saved and comes back', async () => {
		const { view, dialog, allow, gap, set, ok, read } = await setup();
		dialog.open();
		set(allow(), true);
		set(gap(), '0.1');
		ok();
		read();
		const { model } = await loadDocx(await saveDocx(docToModel(view.state.doc, createDocument())));
		expect((model.blocks[0] as Table).writtenProperties).toEqual(SPACING);
	});
});

describe('the cell spacing of a table node', () => {
	it('stays as the document has it when a node of an older editor says nothing', () => {
		const model = createDocument();
		const table: Table = {
			type: 'table',
			id: 'table',
			structureEditable: true,
			writtenProperties: SPACING,
			rows: [[cell('a')]],
		};
		model.blocks = [table];
		const doc = modelToDoc(model);
		const older = doc.type.create(
			doc.attrs,
			doc.children.map((node) =>
				node.type.name === 'table'
					? node.type.create(
							{ ...node.attrs, cellSpacing: null, cellSpacingView: null },
							node.content,
						)
					: node,
			),
		);
		expect((docToModel(older, model).blocks[0] as Table).writtenProperties).toEqual(SPACING);
	});
});
