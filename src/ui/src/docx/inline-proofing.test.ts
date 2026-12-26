// @vitest-environment jsdom
import { createDocument, type DocumentModel } from 'ooxml-core/docx';
import type { ProofingProviders } from 'ooxml-core/embedding';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { afterAll, afterEach, beforeAll, beforeEach, expect, it, vi } from 'vitest';
import './component';
import type { DocxEditorElement } from './component';

// jsdom lays nothing out, and the menu asks where the marked word is.
const { getClientRects, getBoundingClientRect } = Range.prototype;
beforeAll(() => {
	Object.assign(Range.prototype, {
		getClientRects: () => [],
		getBoundingClientRect: () => new DOMRect(),
	});
});
afterAll(() => void Object.assign(Range.prototype, { getClientRects, getBoundingClientRect }));
beforeEach(() => void vi.useFakeTimers({ shouldAdvanceTime: true }));
afterEach(() => {
	document.body.replaceChildren();
	vi.useRealTimers();
});

const settle = () => vi.advanceTimersByTimeAsync(2_000);

/** Knows that `teh` and `wich` are wrong, and that `she go` is. */
function service(more: Partial<ProofingProviders> = {}) {
	const words: string[] = [];
	const passages: string[] = [];
	const proofing: ProofingProviders = {
		asYouType: true,
		spelling: {
			check: async (asked) => {
				words.push(...asked);
				return Object.fromEntries(
					asked
						.filter((word) => word === 'teh' || word === 'wich')
						.map((word) => [word, [word === 'teh' ? 'the' : 'which']]),
				);
			},
		},
		grammar: {
			check: async (asked) => {
				passages.push(...asked.map(({ text }) => text));
				return asked.map(({ text }) => {
					const start = text.indexOf('she go');
					return start < 0 ? [] : [{ start, end: start + 6, kind: 'grammar' as const }];
				});
			},
		},
		...more,
	};
	return { words, passages, proofing };
}

async function open(texts: string[], proofing?: ProofingProviders, model?: Partial<DocumentModel>) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	if (proofing) editor.customization = { proofing };
	document.body.append(editor);
	editor.documentModel = {
		...createDocument(),
		...model,
		blocks: texts.map((text, index) => ({
			type: 'paragraph' as const,
			id: `p${index}`,
			runs: [{ text }],
		})),
	};
	// The part that asks the services is a chunk of its own.
	await vi.dynamicImportSettled();
	await settle();
	const view = () => (editor as unknown as { view: EditorView }).view;
	const marked = () =>
		[...editor.shadowRoot!.querySelectorAll('[aria-invalid]')].map(
			(mark) => `${mark.getAttribute('aria-invalid')}:${mark.textContent}`,
		);
	const select = (word: string) =>
		view().state.doc.descendants((node, pos) => {
			const at = node.isText ? node.text!.indexOf(word) : -1;
			if (at < 0) return;
			const { tr, doc } = view().state;
			view().dispatch(tr.setSelection(TextSelection.create(doc, pos + at + 1)));
		});
	const menu = () =>
		editor.shadowRoot!.querySelector<
			HTMLElement & { state: { label: string; items: { id: string; label: string }[] } }
		>('office-ui-context-menu')!;
	const key = (name: string, init: KeyboardEventInit) => {
		const event = new KeyboardEvent('keydown', {
			key: name,
			bubbles: true,
			composed: true,
			cancelable: true,
			...init,
		});
		view().dom.dispatchEvent(event);
		return event;
	};
	const choose = async (label: string) => {
		const item = menu().state.items.find((one) => one.label === label)!;
		menu().dispatchEvent(new CustomEvent('office-menu-request', { detail: { id: item.id } }));
		await settle();
	};
	return { editor, view, marked, select, menu, key, choose };
}

it('marks what the services find and changes nothing of the document', async () => {
	const { proofing } = service();
	const { editor, view, marked } = await open(['See teh plan, she go now.'], proofing);
	expect(marked()).toEqual(['spelling:teh', 'grammar:she go']);
	expect(view().dom.getAttribute('spellcheck')).toBe('false');
	expect(editor.dirty).toBe(false);
	expect(JSON.stringify(editor.documentModel)).not.toContain('spelling');
});

it.each<[string, Partial<ProofingProviders>, Partial<DocumentModel>]>([
	['the host did not ask for it', { asYouType: false }, {}],
	['the document is protected', {}, { protection: { edit: 'readOnly', enforced: true } }],
	['the document is final', {}, { packageInformation: { customProperties: ['_MarkAsFinal'] } }],
])('sends nothing while %s', async (_name, more, model) => {
	const { proofing, words, passages } = service(more);
	const { marked } = await open(['See teh plan.'], proofing, model);
	expect([...words, ...passages]).toEqual([]);
	expect(marked()).toEqual([]);
});

it('sends nothing while the editor is read only', async () => {
	const { proofing, words, passages } = service();
	const { editor, marked } = await open(['See teh plan.']);
	editor.readOnly = true;
	editor.customization = { proofing };
	await vi.dynamicImportSettled();
	await settle();
	expect([...words, ...passages]).toEqual([]);
	expect(marked()).toEqual([]);
});

it('stops and takes the marks away when the host takes the choice back', async () => {
	const { proofing, words } = service();
	const { editor, view, marked } = await open(['See teh plan.'], proofing);
	const asked = words.length;
	editor.customization = { proofing: { ...proofing, asYouType: false } };
	await settle();
	expect(marked()).toEqual([]);
	expect(view().dom.getAttribute('spellcheck')).toBe('true');
	view().dispatch(view().state.tr.insertText('new ', 1));
	await settle();
	expect(words).toHaveLength(asked);
});

it('keeps the marks where they were while text before them changes', async () => {
	const { proofing } = service();
	const { view, marked } = await open(['See teh plan.', 'Say wich one.'], proofing);
	view().dispatch(view().state.tr.insertText('Now ', 1));
	expect(marked()).toEqual(['spelling:teh', 'spelling:wich']);
	view().dispatch(view().state.tr.delete(9, 12));
	await settle();
	expect(marked()).toEqual(['spelling:wich']);
});

it('puts a suggestion in as one step to undo', async () => {
	const { proofing } = service();
	const { editor, view, marked, select, menu, key, choose } = await open(
		['See teh plan.'],
		proofing,
	);
	select('teh');
	key('F10', { shiftKey: true });
	expect(menu().state.label).toBe('Spelling: teh');
	expect(
		menu()
			.state.items.slice(0, 3)
			.map(({ label }) => label),
	).toEqual(['the', 'Ignore Once', 'Ignore All']);
	await choose('the');
	expect(view().state.doc.textContent).toBe('See the plan.');
	expect(marked()).toEqual([]);
	editor.undo();
	expect(view().state.doc.textContent).toBe('See teh plan.');
});

it('records a suggestion as a tracked change', async () => {
	const { proofing } = service();
	const { view, select, key, choose } = await open(['See teh plan.'], proofing, {
		trackChanges: true,
	});
	select('teh');
	key('F10', { shiftKey: true });
	await choose('the');
	const marks: string[] = [];
	view().state.doc.descendants((node) => {
		for (const { type } of node.marks)
			if (type.name === 'insertion' || type.name === 'deletion')
				marks.push(`${type.name}:${node.text}`);
	});
	expect(marks.sort()).toEqual(['deletion:teh', 'insertion:the']);
});

it('leaves one place or every place of a word alone', async () => {
	const { proofing } = service();
	const { marked, select, key, choose } = await open(['teh first', 'teh second, teh'], proofing);
	select('teh first');
	key('F10', { shiftKey: true });
	await choose('Ignore Once');
	expect(marked()).toHaveLength(2);
	select('teh second');
	key('F10', { shiftKey: true });
	await choose('Ignore All');
	expect(marked()).toEqual([]);
});

it('goes to the next error with Alt+F7, and leaves the key alone without a service', async () => {
	const { proofing } = service();
	const { view, menu, key } = await open(['See teh plan.', 'Say wich one.'], proofing);
	expect(key('F7', { altKey: true }).defaultPrevented).toBe(true);
	const { from, to } = view().state.selection;
	expect(view().state.doc.textBetween(from, to)).toBe('teh');
	expect(menu().state.label).toBe('Spelling: teh');
	document.body.replaceChildren();
	const plain = await open(['See teh plan.']);
	expect(plain.key('F7', { altKey: true }).defaultPrevented).toBe(false);
});

it('leaves the browser its spelling check when the host has only grammar', async () => {
	const { proofing } = service();
	delete proofing.spelling;
	const { view, marked } = await open(['See teh plan, she go now.'], proofing);
	expect(marked()).toEqual(['grammar:she go']);
	expect(view().dom.getAttribute('spellcheck')).toBe('true');
});

it('changes the marked letters only, around a deletion and with their link', async () => {
	const { proofing } = service();
	const { view, select, key, choose } = await open(['See plan.'], proofing);
	const { schema, doc, tr } = view().state;
	const link = schema.marks.link!.create({ href: 'https://example.com/' });
	const deletion = schema.marks.deletion!.create({ author: 'Ada' });
	view().dispatch(
		tr.replaceWith(1, doc.content.size - 1, [
			schema.text('a '),
			schema.text('t', [link]),
			schema.text('XX', [deletion]),
			schema.text('eh', [link]),
			schema.text(' end'),
		]),
	);
	await settle();
	select('a ');
	key('F7', { altKey: true });
	await choose('the');
	const runs: string[] = [];
	view().state.doc.descendants((node) => {
		if (node.isText) runs.push([node.text, ...node.marks.map(({ type }) => type.name)].join(':'));
	});
	expect(runs).toEqual(['a ', 'the:link', 'XX:deletion', ' end']);
});

it('puts a suggestion in after the marks were drawn again behind the menu', async () => {
	const { proofing } = service();
	const { view, select, key, choose } = await open(['See teh plan.', 'More.'], proofing);
	select('teh');
	key('F10', { shiftKey: true });
	view().dispatch(view().state.tr.insertText(' wich', view().state.doc.content.size - 1));
	await settle();
	await choose('the');
	expect(view().state.doc.firstChild!.textContent).toBe('See the plan.');
});

it('changes nothing when the marked text changed behind the menu', async () => {
	const { proofing } = service();
	const { view, select, key, choose } = await open(['See teh plan.'], proofing);
	select('teh');
	key('F10', { shiftKey: true });
	view().dispatch(view().state.tr.insertText('n', 7));
	await choose('the');
	expect(view().state.doc.textContent).toBe('See tenh plan.');
});

it('asks a new service, not the one the host took away', async () => {
	const first = service();
	const second = service();
	const { editor, view } = await open(['See teh plan.'], first.proofing);
	const asked = first.words.length;
	editor.customization = { proofing: second.proofing };
	view().dispatch(view().state.tr.insertText('new ', 1));
	await settle();
	expect(first.words).toHaveLength(asked);
	expect(second.words).toContain('teh');
});
