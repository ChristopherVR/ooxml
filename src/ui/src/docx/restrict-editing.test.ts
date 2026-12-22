// @vitest-environment jsdom
import { afterAll, afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { createDocument, enforceProtection, sectionsOf, type DocumentModel } from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { matchSelection } from './match-selection';
import type { PartsController } from './parts-controller';
import { DocxEditorElement, registerDocxEditor } from './index';

registerDocxEditor();

type Core = { view: EditorView; formatDialogs: { open(kind: 'restrictEditing'): void } };

function mount(
	protection: DocumentModel['protection'],
	protectionUser?: { names?: string[]; groups?: string[] },
	change?: (model: DocumentModel) => void,
) {
	const model = createDocument();
	model.blocks = [
		{
			type: 'paragraph',
			id: 'p1',
			runs: [{ text: 'hello world' }],
			permissions: [{ id: '1', group: 'everyone', from: 6, to: 11 }],
		},
		{ type: 'paragraph', id: 'p2', runs: [{ text: 'locked' }] },
	];
	if (protection) model.protection = protection;
	change?.(model);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	if (protectionUser) editor.customization = { protectionUser };
	editor.documentModel = model;
	document.body.append(editor);
	const core = (editor as unknown as { core: Core }).core;
	return { editor, core, view: core.view };
}

const texts = (view: EditorView) => {
	const result: string[] = [];
	view.state.doc.forEach((node) => result.push(node.textContent));
	return result;
};

/** Opens the pane, which loads on its first use. */
async function openPane(core: Core, editor: DocxEditorElement): Promise<HTMLElement> {
	core.formatDialogs.open('restrictEditing');
	return vi.waitFor(() => {
		const pane = editor.shadowRoot!.querySelector<HTMLElement>('.dve-restrict-pane');
		if (!pane || pane.hidden) throw new Error('The pane has not opened');
		return pane;
	});
}

describe('Restrict Editing', () => {
	// jsdom has no execCommand, which ProseMirror calls when a selection is drawn in a shadow root.
	beforeAll(() => {
		Object.defineProperty(document, 'execCommand', { value: () => false, configurable: true });
	});
	afterAll(() => {
		delete (document as unknown as Record<string, unknown>).execCommand;
	});
	afterEach(() => document.body.replaceChildren());

	it('lets a read only document change only in its editable regions, and highlights them', () => {
		const { view, editor } = mount({ edit: 'readOnly', enforced: true });
		view.dispatch(view.state.tr.insertText('X', 2));
		expect(texts(view)).toEqual(['hello world', 'locked']);
		view.dispatch(view.state.tr.insertText('big ', 7));
		expect(texts(view)).toEqual(['hello big world', 'locked']);
		expect(editor.shadowRoot!.querySelector('.dve-editable-region')?.textContent).toBe('big world');
	});

	it('does not restrict or highlight a document without protection', () => {
		const { view, editor } = mount(undefined);
		view.dispatch(view.state.tr.insertText('X', 2));
		expect(texts(view)[0]).toBe('hXello world');
		expect(editor.shadowRoot!.querySelector('.dve-editable-region')).toBeNull();
	});

	it('forces Track Changes on under tracked changes protection', () => {
		const { view } = mount({ edit: 'trackedChanges', enforced: true });
		view.dispatch(view.state.tr.insertText('X', 14));
		let marked = false;
		view.state.doc.descendants((node) => {
			if (node.marks.some((mark) => mark.type.name === 'insertion')) marked = true;
		});
		expect(marked).toBe(true);
	});

	it('docks the pane beside the page and finds the next editable region', async () => {
		const { core, editor, view } = mount({ edit: 'readOnly', enforced: true });
		const pane = await openPane(core, editor);
		expect(pane.hidden).toBe(false);
		expect(pane.parentElement?.parentElement?.className).toBe('dve-body');
		const button = (text: string) =>
			Array.from(pane.querySelectorAll('button')).find((b) => b.textContent === text)!;
		button('Find next region I can edit').click();
		const { from, to } = view.state.selection;
		expect(view.state.doc.textBetween(from, to)).toBe('world');
		const toggle = pane.querySelector<HTMLInputElement>(
			'input[aria-label="Highlight the regions I can edit"]',
		)!;
		expect(editor.shadowRoot!.querySelector('.dve-editable-region')).not.toBeNull();
		toggle.checked = false;
		toggle.dispatchEvent(new Event('change'));
		expect(editor.shadowRoot!.querySelector('.dve-editable-region')).toBeNull();
	});

	it('starts and stops protection with a password from the Review tab', async () => {
		const { core, editor } = mount(undefined);
		const review = editor.shadowRoot!.querySelector('[data-panel="Review"]')!;
		expect(review.querySelector('[aria-label="Restrict editing"]')).not.toBeNull();
		await openPane(core, editor);
		const root = editor.shadowRoot!;
		const check = (label: string) =>
			root.querySelector<HTMLInputElement>(`input[aria-label="${label}"]`)!;
		const restrict = check('Allow only this type of editing in the document');
		restrict.checked = true;
		restrict.dispatchEvent(new Event('change'));
		const [first, again] = Array.from(
			root.querySelectorAll<HTMLInputElement>('input[type="password"]'),
		);
		first!.value = again!.value = 'pw';
		const click = (text: string) =>
			Array.from(root.querySelectorAll('button'))
				.find((button) => button.textContent === text)!
				.click();
		click('Yes, start enforcing protection');
		const model = () => (editor as unknown as { documentModel: DocumentModel }).documentModel;
		expect(model().protection).toMatchObject({ edit: 'readOnly', enforced: true });
		expect(model().protection?.password).toBeDefined();

		core.formatDialogs.open('restrictEditing');
		const secret = root.querySelector<HTMLInputElement>('input[type="password"]')!;
		secret.value = 'wrong';
		click('Stop protection');
		expect(model().protection?.enforced).toBe(true);
		secret.value = 'pw';
		click('Stop protection');
		expect(model().protection).toEqual({ edit: 'readOnly', enforced: false });
		expect(enforceProtection('readOnly').enforced).toBe(true);
	});

	const forBob = (model: DocumentModel) => {
		const [first, second] = model.blocks;
		if (first?.type !== 'paragraph' || second?.type !== 'paragraph') throw new Error('paragraphs');
		first.permissions = [{ id: '1', user: 'bob@example.com', from: 6, to: 11 }];
		second.permissions = [{ id: '2', group: 'editors', from: 0, to: 6 }];
	};

	it('opens the exceptions of people and groups only for who the host names', () => {
		const readOnly = { edit: 'readOnly', enforced: true } as const;
		const type = (view: EditorView) => {
			view.dispatch(view.state.tr.insertText('X', 8));
			view.dispatch(view.state.tr.insertText('X', view.state.doc.firstChild!.nodeSize + 2));
			return texts(view);
		};
		const unnamed = mount(readOnly, undefined, forBob);
		unnamed.editor.reviewAuthor = 'bob@example.com';
		expect(type(unnamed.view)).toEqual(['hello world', 'locked']);
		expect(type(mount(readOnly, { names: ['Bob@example.com'] }, forBob).view)).toEqual([
			'hello wXorld',
			'locked',
		]);
		expect(type(mount(readOnly, { groups: ['editors'] }, forBob).view)).toEqual([
			'hello world',
			'lXocked',
		]);
	});

	it('lists the people and groups of the file, and adds one', async () => {
		const { core, editor, view } = mount(undefined, undefined, forBob);
		const pane = await openPane(core, editor);
		const names = () =>
			[...pane.querySelectorAll('.dve-restrict-people label')].map((label) => label.textContent);
		expect(names()).toEqual(['Everyone', 'bob@example.com', 'editors']);
		pane.querySelector<HTMLInputElement>('input[type="text"]')!.value = 'Ann';
		[...pane.querySelectorAll('button')].find(({ textContent }) => textContent === 'Add')!.click();
		expect(names()).toContain('Ann');
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 6)));
		pane.querySelector<HTMLInputElement>('input[aria-label="Ann"]')!.click();
		expect(view.state.doc.firstChild!.attrs.permissions).toEqual([
			expect.objectContaining({ user: 'Ann', from: 0, to: 5 }),
			expect.objectContaining({ user: 'bob@example.com', from: 6, to: 11 }),
		]);
	});

	it('sets and clears an exception on every selected range', async () => {
		const { core, editor, view } = mount(undefined);
		const pane = await openPane(core, editor);
		const everyone = () => pane.querySelector<HTMLInputElement>('input[aria-label="Everyone"]')!;
		const second = view.state.doc.firstChild!.nodeSize;
		const ranges = [
			{ from: 7, to: 12 },
			{ from: second + 1, to: second + 7 },
		];
		view.dispatch(view.state.tr.setSelection(matchSelection(view.state.doc, ranges)));
		const regions = () =>
			view.state.doc.children.map((node) =>
				((node.attrs.permissions ?? []) as { from: number; to: number }[]).map((region) => [
					region.from,
					region.to,
				]),
			);
		if (!everyone().checked) everyone().click();
		expect(regions()).toEqual([[[6, 11]], [[0, 6]]]);
		everyone().checked = false;
		everyone().dispatchEvent(new Event('change'));
		expect(regions()).toEqual([[], []]);
	});

	it('edits only the exceptions of a protected header', () => {
		const { editor } = mount({ edit: 'readOnly', enforced: true }, undefined, (model) => {
			model.sections = [
				{
					...sectionsOf(model)[0]!,
					headers: {
						default: {
							partName: 'word/header1.xml',
							blocks: [
								{
									type: 'paragraph',
									id: 'h1',
									runs: [{ text: 'LO open CK' }],
									permissions: [{ id: '9', group: 'everyone', from: 3, to: 7 }],
								},
							],
						},
					},
				},
			];
		});
		const parts = (editor as unknown as { core: { parts: PartsController } }).core.parts;
		const slot = editor.shadowRoot!.querySelector('.dve-header-footer-slot[data-slot="default"]')!;
		slot.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		const view = parts.activeView()!;
		view.dispatch(view.state.tr.insertText('X', 2));
		view.dispatch(view.state.tr.insertText('X', 5));
		const model = (editor as unknown as { documentModel: DocumentModel }).documentModel;
		const block = model.sections![0]!.headers!.default!.blocks[0]!;
		expect(block.type === 'paragraph' && block.runs.map(({ text }) => text).join('')).toBe(
			'LO oXpen CK',
		);
	});
});
