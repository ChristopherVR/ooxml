// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import {
	createDocument,
	loadDocx,
	loadFormulaTableReferences,
	saveDocx,
	type DocumentModel,
	type TextRun,
} from 'ooxml-core/docx';
import { editorFields, fieldLinkAt } from 'ooxml-core/docx/ui';
import { EditorState, TextSelection } from 'prosemirror-state';
import { EditorView } from 'prosemirror-view';
import { history, undo } from 'prosemirror-history';
import JSZip from 'jszip';
import {
	fieldCodeDisplay,
	fieldPlugins,
	lockSelectedFields,
	selectedFields,
	toggleFieldCodes,
	unlinkSelectedFields,
} from './field-commands';
import { updateFields } from './field-update';
import { applyLink, followLinkAt, linkAtSelection, removeLink } from './link-commands';
import { docToModel, modelToDoc } from './model-adapter';

beforeAll(() => {
	Object.assign(Range.prototype, {
		getClientRects: () => [],
		getBoundingClientRect: () => ({ top: 0, left: 0, right: 0, bottom: 0, width: 0, height: 0 }),
	});
});
afterEach(() => document.body.replaceChildren());

const complex = (instr: string, result: string, locked = false): TextRun[] => [
	{ text: '', fieldChar: 'begin', ...(locked && { fieldFlags: { locked: true } }) },
	{ text: '', fieldCode: ` ${instr} ` },
	{ text: '', fieldChar: 'separate' },
	{ text: result, field: { instr }, ...(locked && { fieldFlags: { locked: true } }) },
	{ text: '', fieldChar: 'end' },
];

function documentWith(...runs: TextRun[]): DocumentModel {
	const model = createDocument();
	model.blocks = [
		{ type: 'paragraph', id: 'p', runs },
		{ type: 'paragraph', id: 'target', bookmarks: ['Target'], runs: [{ text: 'Target text' }] },
	];
	return model;
}

const relayout = vi.fn();
function mount(model: DocumentModel) {
	const host = document.createElement('div');
	document.body.append(host);
	return new EditorView(host, {
		state: EditorState.create({
			doc: modelToDoc(model),
			plugins: [history(), ...fieldPlugins({ update: () => {}, relayout })],
		}),
	});
}

/** Puts the caret inside the text `text` of the first paragraph. */
function caretIn(view: EditorView, text: string) {
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (at < 0 && node.isText && node.text!.includes(text)) at = pos + node.text!.indexOf(text) + 1;
		return at < 0;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
}

const firstRuns = (view: EditorView, model: DocumentModel) => {
	const block = docToModel(view.state.doc, model).blocks[0]!;
	return block.type === 'paragraph' ? block.runs : [];
};

describe('editor fields', () => {
	it('finds complex, nested and simple fields with their instructions and results', () => {
		const view = mount(
			documentWith(
				{ text: 'Page ' },
				...complex('PAGE', '3'),
				{ text: ' by ' },
				{ text: 'Ada', field: { instr: 'AUTHOR', simple: true }, fieldInstanceId: 's' },
			),
		);
		const fields = editorFields(view.state.doc);
		expect(fields.map((field) => [field.instr, field.simple])).toEqual([
			['PAGE', false],
			['AUTHOR', true],
		]);
		const page = fields[0]!;
		expect(view.state.doc.textBetween(page.result!.from, page.result!.to)).toBe('3');
		caretIn(view, 'da');
		expect(selectedFields(view.state).map((field) => field.instr)).toEqual(['AUTHOR']);
		view.destroy();
	});
});

describe('Update Field (F9) on a selection', () => {
	it('updates only the selected fields, DATE and PAGE included', () => {
		const model = documentWith(
			...complex('DATE \\@ "yyyy"', '1999'),
			{ text: ' ' },
			...complex('PAGE \\* roman', 'x'),
			{ text: ' ' },
			...complex('TIME \\@ "yyyy"', '1999'),
		);
		const view = mount(model);
		const now = new Date(2026, 11, 6, 10, 30);
		const pages = { numPages: 9, at: () => ({ page: '4', pageNumber: 4, sectionPages: 9 }) };
		caretIn(view, '99');
		const date = selectedFields(view.state)[0]!;
		expect(updateFields(view, () => undefined, model, { now, pages, ranges: [date.result!] })).toBe(
			true,
		);
		expect(view.state.doc.firstChild!.textContent).toBe('2026 x 1999');
		const all = editorFields(view.state.doc).map((field) => field.result!);
		updateFields(view, () => undefined, model, { now, pages, ranges: all });
		expect(view.state.doc.firstChild!.textContent).toBe('2026 iv 2026');
		view.destroy();
	});

	it('replaces stale DOCVARIABLE results with the original Word errors, in bold, on update', async () => {
		const model = documentWith(
			...complex('DOCVARIABLE Missing \\* Upper', 'stale named lookup'),
			{ text: ' / ' },
			...complex('DOCVARIABLE ""', 'stale unnamed lookup'),
			{ text: ' / ' },
			...complex('DOCVARIABLE Client', 'stale valid lookup'),
			{ text: ' / ' },
			...complex('DOCVARIABLE Locked', 'locked result', true),
		);
		model.documentVariables = { Client: 'Acme Ltd' };
		const view = mount(model);
		expect(view.state.doc.firstChild!.textContent).toBe(
			'stale named lookup / stale unnamed lookup / stale valid lookup / locked result',
		);
		expect(updateFields(view, () => undefined, model)).toBe(true);
		expect(updateFields(view, () => undefined, model)).toBe(false);
		const fields = firstRuns(view, model).filter((run) => run.field);
		expect(fields.map(({ text, bold }) => [text, !!bold])).toEqual([
			['Error! No document variable supplied.', true],
			['Error! Document Variable not defined.', true],
			['Acme Ltd', false],
			['locked result', false],
		]);
		const saved = await loadDocx(await saveDocx(docToModel(view.state.doc, model)));
		const first = saved.model.blocks[0];
		expect(
			first?.type === 'paragraph' &&
				first.runs.filter((run) => run.field).map(({ text, bold }) => [text, !!bold]),
		).toEqual(fields.map(({ text, bold }) => [text, !!bold]));
		expect(undo(view.state, view.dispatch)).toBe(true);
		expect(view.state.doc.firstChild!.textContent).toContain('stale named lookup');
		view.destroy();
	});

	it('refreshes a custom date property only when Update Field runs and keeps locked results', async () => {
		const model = documentWith(
			...complex('DOCPROPERTY TestDate', 'stale date'),
			{ text: ' / ' },
			...complex('DOCPROPERTY TestDate', 'locked date', true),
		);
		model.packageProperties = {
			core: {},
			app: {},
			custom: [
				{ name: 'TestDate', type: 'filetime', value: new Date(2026, 8, 7, 23, 55).toISOString() },
			],
		};
		const view = mount(model);
		expect(view.state.doc.firstChild!.textContent).toBe('stale date / locked date');
		expect(updateFields(view, () => undefined, model)).toBe(true);
		expect(view.state.doc.firstChild!.textContent).toBe('2026-09-07 / locked date');
		const reopened = await loadDocx(await saveDocx(docToModel(view.state.doc, model)));
		const first = reopened.model.blocks[0];
		expect(
			first?.type === 'paragraph' && first.runs.filter((run) => run.field).map((run) => run.text),
		).toEqual(['2026-09-07', 'locked date']);
		view.destroy();
	});

	it('updates a formula over table cells, =SUM(ABOVE), with its number picture', async () => {
		const model = createDocument();
		const cell = (id: string, runs: TextRun[]) => ({
			paragraphs: [{ type: 'paragraph' as const, id, runs }],
		});
		model.blocks = [
			{
				type: 'table',
				rows: [
					[cell('h', [{ text: 'Amount' }])],
					[cell('a', [{ text: '1,800.00' }])],
					[cell('b', [{ text: '450.00' }])],
					[cell('t', complex('=SUM(ABOVE) \\# "#,##0.00"', '1.00'))],
				],
			} as unknown as DocumentModel['blocks'][number],
		];
		const view = mount(model);
		const all = editorFields(view.state.doc).map((field) => field.result!);
		const formatMergeNumber = await (
			await import('ooxml-core/docx/mail-merge')
		).loadNumberPicture();
		expect(
			updateFields(view, () => undefined, model, {
				ranges: all,
				numberPicture: formatMergeNumber,
				tableReferences: await loadFormulaTableReferences(),
			}),
		).toBe(true);
		expect(view.state.doc.textContent).toBe('Amount1,800.00450.002,250.00');
		view.destroy();
	});

	it('leaves a locked field alone', () => {
		const model = documentWith(...complex('DATE \\@ "yyyy"', '1999', true));
		const view = mount(model);
		updateFields(view, () => undefined, model, { now: new Date(2026, 0, 1) });
		expect(view.state.doc.firstChild!.textContent).toBe('1999');
		view.destroy();
	});
});

describe('Lock, Unlock and Unlink Fields', () => {
	it('locks the selected field (Ctrl+F11) for the saved file, and unlocks it (Ctrl+Shift+F11)', async () => {
		const model = documentWith(
			...complex('DATE', '1/1/1999'),
			{ text: ' ' },
			...complex('PAGE', '1'),
		);
		const view = mount(model);
		caretIn(view, '/1/');
		expect(lockSelectedFields(view, true)).toBe(true);
		const runs = firstRuns(view, model);
		expect(runs.find((run) => run.fieldChar === 'begin')?.fieldFlags?.locked).toBe(true);
		const saved = await saveDocx({ ...model, blocks: docToModel(view.state.doc, model).blocks });
		const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
		expect(xml.match(/w:fldLock="(1|true)"/g)).toHaveLength(1);
		const reopened = await loadDocx(saved);
		const first = reopened.model.blocks[0]!;
		expect(first.type === 'paragraph' && first.runs[0]?.fieldFlags?.locked).toBe(true);
		updateFields(view, () => undefined, model, { now: new Date(2026, 0, 1) });
		expect(view.state.doc.firstChild!.textContent).toBe('1/1/1999 1');
		caretIn(view, '/1/');
		expect(lockSelectedFields(view, false)).toBe(true);
		expect(firstRuns(view, model).some((run) => run.fieldFlags?.locked)).toBe(false);
		view.destroy();
	});

	it('replaces the selected field with its result (Ctrl+Shift+F9)', () => {
		const model = documentWith({ text: 'On ' }, ...complex('DATE', '1/1/1999'), { text: '.' });
		const view = mount(model);
		caretIn(view, '/1/');
		expect(unlinkSelectedFields(view)).toBe(true);
		expect(view.state.doc.firstChild!.textContent).toBe('On 1/1/1999.');
		const runs = firstRuns(view, model);
		expect(runs.some((run) => run.fieldChar || run.fieldCode !== undefined || run.field)).toBe(
			false,
		);
		view.destroy();
	});
});

describe('Toggle Field Codes', () => {
	it('shows the code of the selected field (Shift+F9) and of every field (Alt+F9)', () => {
		const model = documentWith(
			...complex('PAGE', '3'),
			{ text: ' ' },
			{ text: 'Ada', field: { instr: 'AUTHOR', simple: true }, fieldInstanceId: 's' },
		);
		const view = mount(model);
		relayout.mockClear();
		caretIn(view, 'da');
		expect(toggleFieldCodes(view, false)).toBe(true);
		expect(relayout).toHaveBeenCalledOnce();
		expect(view.dom.querySelector('.dve-field-code-text')?.textContent).toBe('{ AUTHOR }');
		expect(view.dom.querySelector('.dve-field-code-open')).toBeNull();
		expect(fieldCodeDisplay(view.state)).toEqual({ all: false, toggled: new Set(['p:6']) });
		toggleFieldCodes(view, true);
		expect(fieldCodeDisplay(view.state)).toEqual({ all: true, toggled: new Set() });
		expect(view.dom.querySelector('.dve-field-code-open')).not.toBeNull();
		expect(view.dom.querySelector('.dve-field-code')?.getAttribute('data-field-code')).toBe(
			' PAGE ',
		);
		expect(view.dom.querySelectorAll('.dve-field-code-hidden').length).toBeGreaterThan(0);
		toggleFieldCodes(view, true);
		expect(fieldCodeDisplay(view.state)).toBeUndefined();
		expect(view.dom.querySelector('.dve-field-code-hidden')).toBeNull();
		view.destroy();
	});
});

describe('HYPERLINK fields as links', () => {
	const linked = () =>
		documentWith(
			{ text: 'See ' },
			...complex('HYPERLINK "https://example.test/a" \\o "Tip"', 'the site'),
			{ text: ' and ' },
			...complex('REF Target \\h', 'Target text'),
		);

	it('are followed with Ctrl+Click, to the web or to their bookmark', () => {
		const view = mount(linked());
		const open = vi.spyOn(window, 'open').mockReturnValue(null);
		try {
			caretIn(view, 'site');
			expect(followLinkAt(view, view.state.selection.from)).toBe(true);
			expect(open).toHaveBeenCalledWith('https://example.test/a', '_blank', 'noopener,noreferrer');
			caretIn(view, 'arget t');
			const at = view.state.selection.from;
			expect(fieldLinkAt(view.state.doc, at)?.link).toEqual({ anchor: 'Target' });
		} finally {
			open.mockRestore();
			view.destroy();
		}
	});

	it('are edited in their instruction and removed with their field', () => {
		const model = linked();
		const view = mount(model);
		caretIn(view, 'site');
		expect(linkAtSelection(view)).toEqual({ href: 'https://example.test/a', tooltip: 'Tip' });
		expect(applyLink(view, { href: 'https://example.test/b' })).toBe(true);
		const runs = firstRuns(view, model);
		expect(runs.filter((run) => run.fieldCode !== undefined).map((run) => run.fieldCode)).toEqual([
			' HYPERLINK "https://example.test/b" ',
			' REF Target \\h ',
		]);
		expect(runs.some((run) => run.link)).toBe(false);
		caretIn(view, 'site');
		expect(removeLink(view)).toBe(true);
		expect(view.state.doc.firstChild!.textContent).toBe('See the site and Target text');
		expect(firstRuns(view, model).filter((run) => run.fieldChar === 'begin')).toHaveLength(1);
		view.destroy();
	});
});
