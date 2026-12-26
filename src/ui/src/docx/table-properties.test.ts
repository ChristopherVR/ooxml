// @vitest-environment jsdom
import { afterEach, describe, expect, it } from 'vitest';
import {
	createDocument,
	loadDocx,
	saveDocx,
	twips,
	signedTwips,
	type DocumentModel,
	type Table,
} from 'ooxml-core/docx';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { history, undo } from 'prosemirror-history';
import { modelToDoc, docToModel } from './model-adapter';
import { applyTableProperties } from './table-properties';
import { executeTableCommand } from './table-commands';
import { createTablePropertiesDialog } from './table-properties-dialog';
import { stubTextLayout } from './text-layout.fixtures';

const views: EditorView[] = [];
stubTextLayout();
afterEach(() => {
	views.forEach((view) => view.destroy());
	views.length = 0;
	document.body.replaceChildren();
});
function setup(
	allRows = false,
	complex = false,
	alignment: Pick<Table, 'alignment' | 'justification' | 'indentTwips' | 'rightToLeft'> = {},
) {
	const model = createDocument();
	const table: Table = {
		type: 'table',
		id: 'table',
		...alignment,
		structureEditable: !complex,
		cellMargins: { left: signedTwips(108) },
		rowProperties: [
			{ heightTwips: twips(360), heightRule: 'exact', header: true },
			{ heightTwips: twips(720), heightRule: 'atLeast', cantSplit: true },
		],
		rows: [0, 1].map((index) => [
			{
				paragraphs: [{ type: 'paragraph', id: `p${index}`, runs: [{ text: `row${index}` }] }],
				margins: { top: signedTwips(40) },
			},
		]),
	};
	model.blocks = [table];
	return openModel(model, allRows);
}

function openModel(model: DocumentModel, allRows = false) {
	const doc = modelToDoc(model);
	let last = 0;
	doc.descendants((node, pos) => {
		if (node.attrs.id === 'p1') last = pos + 1;
	});
	const view = new EditorView(document.body.appendChild(document.createElement('div')), {
		state: EditorState.create({
			doc,
			selection: TextSelection.create(doc, 4, allRows ? last + 1 : 4),
			plugins: [history()],
		}),
	});
	views.push(view);
	// With the cursor in the editor, an undo also scrolls to it.
	view.focus();
	const read = () => docToModel(view.state.doc, model).blocks[0] as Table;
	const dialog = createTablePropertiesDialog(() => view);
	document.body.append(dialog.element);
	const input = (name: string) =>
		dialog.element.querySelector<HTMLInputElement>(`[aria-label="${name}"]`)!;
	const change = (name: string, value: string | boolean) => {
		const control = input(name);
		if (typeof value === 'boolean') control.checked = value;
		else control.value = value;
		control.dispatchEvent(new Event('input', { bubbles: true }));
	};
	const submit = () =>
		[...dialog.element.querySelectorAll('button')]
			.find((button) => button.textContent === 'OK')!
			.click();
	return { view, model, read, dialog, input, change, submit };
}
describe('Table Properties', () => {
	it('requires an explicit height before applying a newly specified mixed-row height', () => {
		const { view, dialog, input, change, submit, read } = setup(true);
		const original = view.state.doc;
		dialog.open();
		const height = input('Height (inches)');
		const ok = [...dialog.element.querySelectorAll('button')].find(
			(button) => button.textContent === 'OK',
		)!;
		const message = dialog.element.querySelector('[role="alert"]')!;
		expect(height.value).toBe('');
		expect(height.hasAttribute('aria-invalid')).toBe(false);
		expect(ok.disabled).toBe(false);
		change('Specify height', false);
		change('Specify height', true);
		expect(ok.disabled).toBe(true);
		expect(height.getAttribute('aria-invalid')).toBe('true');
		expect(height.getAttribute('aria-describedby')).toBe(message.id);
		expect(view.state.doc.eq(original)).toBe(true);
		change('Height (inches)', '0.4');
		expect(height.hasAttribute('aria-invalid')).toBe(false);
		expect(height.hasAttribute('aria-describedby')).toBe(false);
		submit();
		expect(dialog.isOpen).toBe(false);
		expect(read().rowProperties?.map((row) => row.heightTwips)).toEqual([576, 576]);
	});

	it('saves edited properties into a new DOCX and patches an opened package on the next save', async () => {
		const { view, model } = setup();
		applyTableProperties(
			view,
			{ header: true, cantSplit: true, heightTwips: twips(540), heightRule: 'exact' },
			{ bottom: signedTwips(144) },
		);
		const loaded = await loadDocx(await saveDocx(docToModel(view.state.doc, model)));
		expect((loaded.model.blocks[0] as Table).rowProperties![0]).toEqual({
			header: true,
			cantSplit: true,
			heightTwips: 540,
			heightRule: 'exact',
		});
		const state = EditorState.create({ doc: modelToDoc(loaded.model) });
		const updated = state.tr.setNodeMarkup(1, undefined, {
			...state.doc.nodeAt(1)!.attrs,
			properties: { header: false },
		});
		const reopened = await loadDocx(await loaded.save(docToModel(updated.doc, loaded.model)));
		// Explicitly turning off a repeating header must survive saving; omission inherits the style.
		expect((reopened.model.blocks[0] as Table).rowProperties![0]).toEqual({ header: false });
		expect((reopened.model.blocks[0] as Table).cellMargins).toEqual({ left: 108, bottom: 144 });
	});
	it('edits whole-table alignment independently of rows and cells and keeps logical alignment until changed', async () => {
		const { view, model, dialog, input, change, submit, read } = setup(false, false, {
			alignment: 'left',
			justification: 'start',
			indentTwips: signedTwips(600),
		});
		const before = read();
		dialog.open();
		expect(input('Table alignment').value).toBe('left');
		submit();
		expect(read()).toEqual(before);
		dialog.open();
		change('Table alignment', 'right');
		submit();
		const after = read();
		expect(after).toEqual({ ...before, alignment: 'right', justification: 'right' });
		expect(after.rows).toEqual(before.rows);
		const loaded = await loadDocx(await saveDocx(model));
		const edited = await loadDocx(await loaded.save(docToModel(view.state.doc, loaded.model)));
		expect(edited.model.blocks[0]).toMatchObject({
			alignment: 'right',
			justification: 'right',
			indentTwips: 600,
		});
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(read()).toEqual(before);
	});

	it('edits a signed left indent in one undo step without changing alignment, widths or cells', async () => {
		const { model } = setup(false, false, {
			alignment: 'left',
			justification: 'start',
			indentTwips: signedTwips(720),
		});
		const loaded = await loadDocx(await saveDocx(model));
		const { view, dialog, input, change, submit, read } = openModel(loaded.model);
		const label = 'Indent from left (inches)';
		const before = read();
		dialog.open();
		expect(input(label).value).toBe('0.5');
		change(label, '-0.25');
		submit();
		expect(read()).toEqual({ ...before, indentTwips: -360 });
		const edited = await loadDocx(await loaded.save(docToModel(view.state.doc, loaded.model)));
		expect(edited.model.blocks[0]).toMatchObject({
			justification: before.justification,
			indentTwips: -360,
		});
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(read()).toEqual(before);
	});

	it('validates the indent only when left is selected, retaining the old value otherwise', () => {
		const { dialog, input, change, submit, read } = setup(false, false, {
			alignment: 'left',
			indentTwips: signedTwips(720),
		});
		const label = 'Indent from left (inches)';
		dialog.open();
		change(label, '');
		submit();
		expect(dialog.isOpen).toBe(true);
		change('Table alignment', 'center');
		expect(input(label).disabled).toBe(true);
		submit();
		expect(read()).toMatchObject({ alignment: 'center', indentTwips: 720 });

		dialog.open();
		expect(input(label).disabled).toBe(true);
		change('Table alignment', 'left');
		expect(input(label).disabled).toBe(false);
		expect(input(label).value).toBe('0.5');
		change(label, '0');
		submit();
		expect(read()).toMatchObject({ alignment: 'left', indentTwips: 0 });
	});

	it('saves a cleared indent and alignment as none', () => {
		const { view, read } = setup(false, false, {
			alignment: 'right',
			justification: 'end',
			indentTwips: signedTwips(720),
		});
		expect(read()).toMatchObject({ justification: 'end', indentTwips: 720 });
		const table = view.state.doc.firstChild!;
		view.dispatch(
			view.state.tr.setNodeMarkup(0, undefined, {
				...table.attrs,
				alignment: null,
				indentTwips: null,
			}),
		);
		expect(read().alignment).toBeUndefined();
		expect(read().justification).toBeUndefined();
		expect(read().indentTwips).toBeUndefined();
	});

	it('turns a table round in one undo step and names the sides as they are seen', () => {
		const { view, dialog, input, change, submit, read } = setup(false, false, {
			alignment: 'left',
			indentTwips: signedTwips(720),
		});
		const before = read();
		dialog.open();
		expect(input('Table direction').value).toBe('ltr');
		change('Table direction', 'rtl');
		input('Table direction').dispatchEvent(new Event('change', { bubbles: true }));
		// The rows start at the right now, and the indent counts from there.
		expect(input('Table alignment').value).toBe('right');
		expect(input('Indent from right (inches)').value).toBe('0.5');
		submit();
		expect(read()).toEqual({ ...before, rightToLeft: true });
		expect(view.dom.querySelector('table')!.getAttribute('dir')).toBe('rtl');

		dialog.open();
		change('Table alignment', 'left');
		expect(input('Indent from right (inches)').disabled).toBe(true);
		submit();
		expect(read()).toMatchObject({ rightToLeft: true, alignment: 'right' });

		undo(view.state, view.dispatch);
		undo(view.state, view.dispatch);
		expect(read()).toEqual(before);
		expect(view.dom.querySelector('table')!.hasAttribute('dir')).toBe(false);
	});

	it('applies row and default margin changes in one undo step and keeps cell overrides', () => {
		const { view, read } = setup();
		const before = read();
		expect(
			applyTableProperties(
				view,
				{ heightTwips: twips(500), cantSplit: true },
				{ top: signedTwips(144) },
			),
		).toBe(true);
		expect(read().rowProperties).toEqual([
			{ heightTwips: 500, heightRule: 'exact', header: true, cantSplit: true },
			before.rowProperties![1],
		]);
		expect(read().cellMargins).toEqual({ left: 108, top: 144 });
		expect(read().rows[0]![0]!.margins).toEqual({ top: 40 });
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(read()).toEqual(before);
	});
	it('keeps properties attached to surviving rows through insertion, deletion and column edits', () => {
		const { view, read } = setup();
		executeTableCommand(view, 'rowBefore');
		// Word 16 gives a new row the properties of the row it was inserted from.
		expect(read().rowProperties).toEqual([
			{ heightTwips: 360, heightRule: 'exact', header: true },
			{ heightTwips: 360, heightRule: 'exact', header: true },
			{ heightTwips: 720, heightRule: 'atLeast', cantSplit: true },
		]);
		executeTableCommand(view, 'columnAfter');
		expect(read().rowProperties![2]).toMatchObject({ cantSplit: true, heightTwips: 720 });
		const { doc, selection } = view.state;
		expect(selection.$head.parent.attrs.id).toBe('p0');
		// Select the first paragraph in the inserted row before deleting that row.
		view.dispatch(view.state.tr.setSelection(TextSelection.create(doc, 4)));
		executeTableCommand(view, 'deleteRow');
		expect(read().rowProperties![0]).toMatchObject({ header: true, heightRule: 'exact' });
	});
	it('shows mixed rows and changes only touched fields', () => {
		const { dialog, input, change, submit, read } = setup(true);
		dialog.open();
		expect(input('Height (inches)').value).toBe('');
		expect(input('Allow row to break across pages').indeterminate).toBe(true);
		expect(input('Repeat as header row at the top of each page').indeterminate).toBe(true);
		change('Allow row to break across pages', false);
		submit();
		expect(read().rowProperties).toEqual([
			{ heightTwips: 360, heightRule: 'exact', header: true, cantSplit: true },
			{ heightTwips: 720, heightRule: 'atLeast', cantSplit: true },
		]);
	});
	it('clears specified height, validates measurements and cancels without editing', () => {
		const { dialog, change, submit, read } = setup();
		dialog.open();
		change('Top', '-1');
		submit();
		expect(dialog.isOpen).toBe(true);
		expect(read().cellMargins).toEqual({ left: 108 });
		dialog.close();
		dialog.open();
		change('Specify height', false);
		submit();
		expect(read().rowProperties![0]).toEqual({ header: true });
	});
	it('refuses formatting in complex tables and read-only views', () => {
		const { view, dialog } = setup(false, true);
		dialog.open();
		expect(dialog.isOpen).toBe(false);
		expect(applyTableProperties(view, { header: true }, {})).toBe(false);
		const simple = setup();
		simple.view.setProps({ editable: () => false });
		expect(applyTableProperties(simple.view, { header: true }, {})).toBe(false);
	});
});
