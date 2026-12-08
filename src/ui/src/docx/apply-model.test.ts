// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from 'vitest';
import { undo } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { createDocument, type DocumentModel, type Paragraph } from 'ooxml-core/docx';
import { fillContentControls, type ContentControlFillData } from 'ooxml-core/docx/content-controls';
import {
	cell,
	paragraph,
	run,
	sdt,
	table,
	template,
} from '../../../core/docx/content-controls/test-fixture';
import type { EditorCore } from './editor-core';
import { withBlankHeaderFooter } from './header-footer-commands';
import { DocxEditorElement, registerDocxEditor } from './index';
import { must } from './test-support';

registerDocxEditor();
afterEach(() => document.body.replaceChildren());

const internals = (editor: DocxEditorElement) =>
	editor as unknown as { view: EditorView; core: EditorCore };

function mount(model: DocumentModel) {
	const editor = document.createElement('docx-editor');
	editor.documentModel = model;
	document.body.append(editor);
	return editor;
}

/** A small invoice: a repeated recipient, inline values, a repeated table row, an optional block. */
const invoice = () =>
	template(
		paragraph(run('Invoice')) +
			sdt('cc_recipient_template', paragraph(run('Recipient'))) +
			paragraph(run('Dear client')) +
			paragraph(run('Number ') + sdt('cc_invoice_number', run('n'))) +
			table(
				`<w:tr>${cell(paragraph(run('Item')))}${cell(paragraph(run('Qty')))}</w:tr>` +
					`<w:tr>${cell(paragraph(sdt('cc_item_template_name', run('i'))))}${cell(paragraph(sdt('cc_item_template_qty', run('q'))))}</w:tr>`,
			) +
			paragraph(run('Total ') + sdt('cc_total_ttc', run('t'))) +
			sdt('cc_mention_legal_optional', paragraph(run('Legal'))) +
			paragraph(run('Thanks')),
	);

const OPTIONS = {
	optionalSuffix: '_optional',
	lock: { cc_invoice_number: 'sdtContentLocked', cc_total_ttc: 'contentLocked' },
} as const;
const data = (number: string, items: string[], legal: string): ContentControlFillData => ({
	values: {
		cc_invoice_number: number,
		cc_total_ttc: `${items.length}0.00`,
		cc_mention_legal_optional: legal,
	},
	repeat: {
		cc_recipient_template: [{ cc_recipient_template: 'Ada' }],
		cc_item: items.map((name) => ({ name, qty: '1' })),
	},
});
const text = (view: EditorView) => view.state.doc.textBetween(0, view.state.doc.content.size, '|');

describe('applyDocumentModel', () => {
	it('applies a refilled template in place, keeping typing, the selection and its undo', async () => {
		const source = await invoice();
		const editor = mount(
			fillContentControls(source.model, data('F-1', ['Pen'], 'Paid'), OPTIONS).model,
		);
		const { view } = internals(editor);
		// Between two controls, outside both, the user types and leaves the caret.
		let at = 0;
		view.state.doc.descendants((node, pos) => {
			if (node.isText && node.text === 'Dear client') at = pos + node.nodeSize;
		});
		const before = text(view);
		view.dispatch(view.state.tr.insertText(' and partner', at));
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
		// The number is locked: an edit of it is refused.
		const number = text(view).indexOf('F-1');
		let inside = 0;
		view.state.doc.descendants((node, pos) => {
			if (node.isText && node.text === 'F-1') inside = pos + 1;
		});
		view.dispatch(view.state.tr.insertText('X', inside));
		expect(text(view).indexOf('F-1')).toBe(number);
		expect(before).toBe(
			'Invoice|Ada|Dear client|Number F-1|Item|Qty|Pen|1|Total 10.00|Paid|Thanks',
		);
		editor.markClean();
		const changes: DocumentModel[] = [];
		const dirty: boolean[] = [];
		editor.addEventListener('document-change', (event) => changes.push(event.detail));
		editor.addEventListener('dirty-change', (event) => dirty.push(event.detail));

		const refilled = fillContentControls(
			must(editor.documentModel),
			data('F-2', ['Pen', 'Ink'], ''),
			{ ...OPTIONS, template: source.model },
		);
		editor.applyDocumentModel(refilled.model);

		expect(internals(editor).view).toBe(view);
		const filled =
			'Invoice|Ada|Dear client and partner|Number F-2|Item|Qty|Pen|1|Ink|1|Total 20.00|Thanks';
		expect(text(view)).toBe(filled);
		const caret = view.state.selection.$head;
		expect([caret.parent.textContent, caret.parentOffset]).toEqual(['Dear client and partner', 11]);
		expect(changes).toHaveLength(1);
		expect(changes[0]).toBe(editor.documentModel);
		expect(dirty).toEqual([true]);
		expect(editor.dirty).toBe(true);

		// The host's values are not in the undo history: Undo takes back the user's typing.
		undo(view.state, view.dispatch);
		expect(text(view)).toBe(filled.replace(' and partner', ''));
	});

	it('takes headers from the model and keeps the zoom and the page layout', async () => {
		let n = 0;
		const base = createDocument();
		base.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Body' }] }];
		const withHeader = (label: string): DocumentModel => {
			const model = withBlankHeaderFooter(base, 'headers', () => `h${n++}`);
			const header = must(model.sections?.[0]?.headers?.default);
			(header.blocks[0] as Paragraph).runs = [{ text: label }];
			return model;
		};
		const editor = mount(withHeader('Old header'));
		const { core, view } = internals(editor);
		core.pages.setZoom(150);
		const reset = core.shell.printLayout ? vi.spyOn(core.shell.printLayout, 'reset') : undefined;
		const headerText = () =>
			(must(editor.documentModel?.sections?.[0]?.headers?.default).blocks[0] as Paragraph).runs
				.map((r) => r.text)
				.join('');

		editor.applyDocumentModel(withHeader('New header'));

		expect(headerText()).toBe('New header');
		expect(internals(editor).view).toBe(view);
		expect(core.pages.zoom).toBe(1.5);
		expect(reset).not.toHaveBeenCalled();
		expect(editor.shadowRoot?.textContent).toContain('New header');
		expect(editor.shadowRoot?.textContent).not.toContain('Old header');
	});

	it('updates the current view when the incoming model first enables Restrict Editing', () => {
		const model = createDocument();
		model.blocks = [{ type: 'paragraph', id: 'p1', runs: [{ text: 'Before' }] }];
		const editor = mount(model);
		const { view } = internals(editor);
		const changes = vi.fn();
		editor.addEventListener('document-change', changes);

		editor.applyDocumentModel({
			...model,
			blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text: 'After' }] }],
			protection: { enforced: true, edit: 'readOnly' },
		});

		expect(internals(editor).view).toBe(view);
		expect(text(view)).toBe('After');
		expect(changes).toHaveBeenCalledOnce();
		expect(editor.dirty).toBe(true);
		view.dispatch(view.state.tr.insertText('X', 1));
		expect(text(view)).toBe('After');
	});

	it('replaces the document as the setter does when Restrict Editing refuses the change', () => {
		const model = (text: string): DocumentModel => ({
			...createDocument(),
			blocks: [{ type: 'paragraph', id: 'p1', runs: [{ text }] }],
			protection: { enforced: true, edit: 'readOnly' },
		});
		const editor = mount(model('Before'));
		const { view } = internals(editor);
		const next = model('After');
		editor.applyDocumentModel(next);
		expect(editor.documentModel).toBe(next);
		expect(internals(editor).view).not.toBe(view);
		expect(text(internals(editor).view)).toBe('After');
	});

	it('is the documentModel setter before the editor is on a page', async () => {
		const editor = document.createElement('docx-editor');
		const changes: unknown[] = [];
		editor.addEventListener('document-change', (event) => changes.push(event.detail));
		const model = (await invoice()).model;
		editor.applyDocumentModel(model);
		expect(editor.documentModel).toBe(model);
		expect(changes).toHaveLength(0);
		expect(editor.dirty).toBe(false);
	});
});
