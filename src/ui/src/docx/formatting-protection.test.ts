// @vitest-environment jsdom
// "Limit formatting to a selection of styles" in the mounted editor, with its full set of plugins.
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';
import { undo, redo } from 'prosemirror-history';
import { AllSelection, TextSelection } from 'prosemirror-state';
import { Slice, type Node } from 'prosemirror-model';
import { EditorView } from 'prosemirror-view';
import { createDocument, type Block, type DocumentModel, type TextRun } from 'ooxml-core/docx';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import { acceptAllChanges, applyWordLink, rejectAllChanges } from 'ooxml-core/docx/ui';
import { wordAddInSelection } from './add-in-selection';
import { insertCaption } from './caption-commands';
import type { EditorCore } from './editor-core';
import { updateFields } from './field-update';
import { withBlankHeaderFooter } from './header-footer-commands';
import { CollaborationAuthority, registerDocxEditor, type DocxEditorElement } from './index';
import { modelToDoc } from './model-adapter';
import { insertTable } from './ribbon-commands';
import { SearchController } from './search-controller';
import { pastePayload } from './paste-options';

registerDocxEditor();
beforeAll(() => {
	// jsdom has neither, and ProseMirror's paste and focus ask for them.
	vi.stubGlobal('ClipboardEvent', globalThis.ClipboardEvent ?? class extends Event {});
	Object.assign(document, { execCommand: () => false });
	vi.spyOn(EditorView.prototype, 'focus').mockImplementation(() => {});
	return () => {
		vi.unstubAllGlobals();
		vi.restoreAllMocks();
		delete (document as unknown as { execCommand?: unknown }).execCommand;
	};
});
const sessions: CollabSession[] = [];
afterEach(() => {
	document.body.replaceChildren();
	for (const session of sessions.splice(0)) session.destroy();
});

const LIMITED = { edit: 'none', enforced: true, formatting: true } as const;
const REASON = 'Editing is restricted by document protection';
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
const viewOf = (editor: DocxEditorElement) => coreOf(editor).view!;

const p = (id: string, runs: TextRun[], rest: Partial<Block> = {}): Block =>
	({ type: 'paragraph', id, runs, ...rest }) as Block;
/** "plain **bold** tail", a centred paragraph and a list item. */
const mixed = (): Block[] => [
	p('a', [{ text: 'plain ' }, { text: 'bold', bold: true }, { text: ' tail' }]),
	p('b', [{ text: 'centre' }], { align: 'center' } as Partial<Block>),
	p('c', [{ text: 'item' }], { numbering: { numId: 1, level: 0 } } as Partial<Block>),
];
function mount(blocks = mixed(), rest: Partial<DocumentModel> = {}, limited = true) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editor.documentModel = {
		...createDocument(),
		blocks,
		...(limited && { protection: LIMITED }),
		...rest,
	};
	return editor;
}
/** The document's text with its marks and paragraph formatting, without ids and dates. */
function shown(doc: Node): string {
	const parts: string[] = [];
	doc.descendants((node) => {
		if (node.isInline)
			parts.push(`${node.text ?? node.type.name}[${node.marks.map((mark) => mark.type.name)}]`);
		else if (node.type.name === 'paragraph') {
			const { align, numId, ilvl, style, markRevision } = node.attrs;
			parts.push(`¶${JSON.stringify([align, numId, ilvl, style, markRevision?.kind ?? null])}`);
		} else parts.push(node.type.name);
	});
	return parts.join(' ');
}
function select(view: EditorView, from: number, to = from) {
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, from, to)));
}
/** The position of `text` in the document. */
function find(view: EditorView, text: string): number {
	let found = -1;
	view.state.doc.descendants((node, pos) => {
		const at = node.text?.indexOf(text) ?? -1;
		if (found < 0 && at >= 0) found = pos + at;
	});
	expect(found).toBeGreaterThan(-1);
	return found;
}
function key(view: EditorView, name: string, init: KeyboardEventInit = {}) {
	const event = new KeyboardEvent('keydown', { key: name, cancelable: true, ...init });
	return Boolean(view.someProp('handleKeyDown', (handle) => handle(view, event)));
}
function type(view: EditorView, text: string) {
	for (const char of text) {
		const { from, to } = view.state.selection;
		const insert = () => view.state.tr.insertText(char, from, to);
		if (!view.someProp('handleTextInput', (handle) => handle(view, from, to, char, insert)))
			view.dispatch(insert());
	}
}
const notices = (editor: DocxEditorElement) =>
	[...editor.shadowRoot!.querySelectorAll('.dve-protection-notice')].map((el) => el.textContent);

type Edit = (editor: DocxEditorElement, view: EditorView) => void;
/** Edits that are not formatting: the result is the same with the protection and without it. */
const ORDINARY: Record<string, Edit> = {
	'typing beside and in bold text': (_editor, view) => {
		for (const at of [7, 9, 11, 1]) {
			select(view, at);
			type(view, 'xy');
		}
	},
	'typing over a mixed selection': (_editor, view) => {
		select(view, 3, 14);
		type(view, 'q');
	},
	'Enter in bold, centred and list text': (_editor, view) => {
		for (const text of ['ld', 'ntre', 'em']) {
			select(view, find(view, text));
			key(view, 'Enter');
		}
	},
	'Enter twice at the end of a list': (_editor, view) => {
		select(view, find(view, 'item') + 4);
		key(view, 'Enter');
		key(view, 'Enter');
		type(view, 'after');
	},
	'joining paragraphs': (_editor, view) => {
		select(view, find(view, 'centre'));
		key(view, 'Backspace');
		select(view, find(view, 'item'));
		key(view, 'Backspace');
	},
	'deleting across paragraphs, then undo and redo': (_editor, view) => {
		select(view, 3, find(view, 'item') + 2);
		key(view, 'Backspace');
		undo(view.state, view.dispatch);
		redo(view.state, view.dispatch);
		undo(view.state, view.dispatch);
	},
	'deleting everything and typing': (_editor, view) => {
		view.dispatch(view.state.tr.setSelection(new AllSelection(view.state.doc)));
		key(view, 'Backspace');
		type(view, 'new');
	},
	'moving bold text': (_editor, view) => {
		const bold = view.state.doc.slice(7, 11);
		view.dispatch(view.state.tr.delete(7, 11).insert(3, bold.content).setMeta('uiEvent', 'drop'));
	},
	'moving a centred paragraph': (_editor, view) => {
		const pos = view.state.doc.child(0).nodeSize;
		const node = view.state.doc.child(1);
		view.dispatch(view.state.tr.delete(pos, pos + node.nodeSize).insert(0, node));
	},
	'a page break, a line break and a link': (_editor, view) => {
		select(view, 9);
		key(view, 'Enter', { shiftKey: true });
		key(view, 'Enter', { ctrlKey: true });
		select(view, 1, 4);
		applyWordLink({ href: 'https://example.com' })(view.state, view.dispatch, view);
	},
	'inserting tables': (_editor, view) => {
		for (const text of ['ain', 'ntre']) {
			select(view, find(view, text));
			insertTable(view, undefined, { rows: 2, columns: 2 });
		}
	},
	'find and replace': (_editor, view) => {
		const search = new SearchController(() => view);
		search.search('l', {});
		expect(search.replaceAll('LL')).toBe(3);
	},
	'updating fields': (editor, view) => {
		for (const text of ['ain', 'ntre'])
			insertCaption(view, {
				...{ label: 'Figure', labelText: 'Figure', text, position: 'above' },
				style: 'Caption',
			});
		updateFields(view, () => '1', coreOf(editor).model);
	},
	'text from an add-in': (_editor, view) => {
		const add = wordAddInSelection(() => view);
		select(view, 9);
		expect(add.writeText('one')).toBe(true);
		select(view, find(view, 'ntre'));
		expect(add.writeText('two\nthree')).toBe(true);
	},
	'autocorrected text': (_editor, view) => {
		select(view, find(view, 'centre') + 6);
		type(view, ' teh (c) ');
	},
	'text the host changes': (editor) => {
		const { documentModel } = editor;
		const blocks = structuredClone(documentModel!.blocks);
		(blocks[0] as { runs: TextRun[] }).runs[1]!.text = 'bolder';
		editor.applyDocumentModel({ ...documentModel!, blocks });
	},
};

describe('ordinary edits under formatting protection', () => {
	for (const tracked of [false, true])
		for (const [name, edit] of Object.entries(ORDINARY))
			it(`${name}${tracked ? ' with Track Changes' : ''}`, () => {
				const results = [false, true].map((limited) => {
					const editor = mount(mixed(), { trackChanges: tracked }, limited);
					const before = shown(viewOf(editor).state.doc);
					edit(editor, viewOf(editor));
					const after = shown(viewOf(editor).state.doc);
					if (!name.includes('undo')) expect(after).not.toBe(before);
					return after;
				});
				expect(results[1]).toBe(results[0]);
			});

	it('records the deletion of bold text under tracked changes protection', () => {
		const editor = mount(mixed(), { protection: { ...LIMITED, edit: 'trackedChanges' } });
		const view = viewOf(editor);
		select(view, 7, 11);
		key(view, 'Backspace');
		expect(shown(view.state.doc)).toContain('bold[bold,deletion]');
		select(view, 2, find(view, 'ntre'));
		key(view, 'Backspace');
		expect(view.state.doc.textContent).toBe('plain bold tailcentreitem');
	});

	it('accepts and rejects tracked formatting', () => {
		for (const resolve of [acceptAllChanges, rejectAllChanges]) {
			const results = [false, true].map((limited) => {
				const editor = mount(mixed(), { trackChanges: true }, false);
				select(viewOf(editor), 1, 4);
				key(viewOf(editor), 'b', { ctrlKey: true });
				key(viewOf(editor), 'e', { ctrlKey: true });
				const { protection: _none, ...model } = editor.documentModel!;
				editor.documentModel = { ...model, ...(limited && { protection: LIMITED }) };
				const view = viewOf(editor);
				expect(view.state.doc.firstChild!.attrs.formatRevision).toBeTruthy();
				expect(resolve(view)).toBe(true);
				expect(view.state.doc.firstChild!.attrs.formatRevision).toBeNull();
				return shown(view.state.doc);
			});
			expect(results[1]).toBe(results[0]);
		}
	});

	it('numbers notes', () => {
		const editor = mount();
		for (const text of ['ntre', 'ain']) {
			select(viewOf(editor), find(viewOf(editor), text));
			key(viewOf(editor), 'f', { ctrlKey: true, altKey: true });
		}
		const labels: unknown[] = [];
		viewOf(editor).state.doc.descendants((node) => {
			if (node.type.name === 'noteReference') labels.push([node.attrs.number, node.attrs.label]);
		});
		expect(labels).toEqual([
			[1, '1'],
			[2, '2'],
		]);
	});

	it('operates a check box form field', () => {
		const formField = { kind: 'checkBox', name: 'C', enabled: true, default: false };
		const editor = mount([
			p('a', [
				{ text: '', fieldChar: 'begin', formField } as TextRun,
				{ text: '', fieldInstruction: 'FORMCHECKBOX' } as TextRun,
				{ text: '', fieldChar: 'end' } as TextRun,
				{ text: 'x' },
			]),
		]);
		const view = viewOf(editor);
		let at = -1;
		view.state.doc.descendants((node, pos) => {
			if (String(node.attrs.format).includes('checkBox')) at = pos;
		});
		const format = JSON.parse(view.state.doc.nodeAt(at)!.attrs.format);
		format.formField.checked = true;
		view.dispatch(view.state.tr.setNodeAttribute(at, 'format', JSON.stringify(format)));
		expect(view.state.doc.nodeAt(at)!.attrs.format).toContain('"checked":true');
		// The same attribute also holds the marker's formatting, which is refused.
		view.dispatch(
			view.state.tr.setNodeAttribute(at, 'format', JSON.stringify({ ...format, bold: true })),
		);
		expect(view.state.doc.nodeAt(at)!.attrs.format).not.toContain('bold');
	});
});

/** Edits that format: refused as a whole, with the reason shown. */
const FORMATTING: Record<string, Edit> = {
	'Ctrl+B on a selection': (_editor, view) => {
		select(view, 1, 4);
		key(view, 'b', { ctrlKey: true });
	},
	'taking bold off a selection': (_editor, view) => {
		select(view, 7, 11);
		key(view, 'b', { ctrlKey: true });
	},
	'Ctrl+Space on a selection': (_editor, view) => {
		select(view, 7, 11);
		key(view, ' ', { ctrlKey: true });
		view.dispatch(view.state.tr.removeMark(7, 11));
	},
	'Ctrl+E': (_editor, view) => {
		select(view, 1);
		key(view, 'e', { ctrlKey: true });
	},
	'Tab in a list': (_editor, view) => {
		select(view, find(view, 'item'));
		key(view, 'Tab');
	},
	'replacing text by the same text in bold': (_editor, view) => {
		const { schema } = view.state;
		view.dispatch(view.state.tr.replaceWith(1, 6, schema.text('plain', [schema.mark('bold')])));
	},
	'replacing a paragraph by a formatted one': (_editor, view) => {
		const first = view.state.doc.firstChild!;
		const next = first.type.create({ ...first.attrs, align: 'right' }, first.content);
		view.dispatch(view.state.tr.replaceWith(0, first.nodeSize, next));
	},
	'inserting formatted text': (_editor, view) => {
		const { schema } = view.state;
		view.dispatch(view.state.tr.insert(2, schema.text('new', [schema.mark('italic')])));
	},
	'a locked style': (_editor, view) => {
		view.dispatch(view.state.tr.setNodeAttribute(0, 'style', 'Quote'));
	},
};

describe('formatting under formatting protection', () => {
	const latentStyles = { defaults: {}, exceptions: [{ name: 'Quote', locked: true }] };
	for (const [name, edit] of Object.entries(FORMATTING))
		it(`refuses ${name} and says why`, async () => {
			const editor = mount(mixed(), { latentStyles });
			const { doc } = viewOf(editor).state;
			edit(editor, viewOf(editor));
			expect(shown(viewOf(editor).state.doc)).toBe(shown(doc));
			await vi.waitFor(() => expect(notices(editor)).toEqual([REASON]));
		});

	it('applies the formatting of a model the host sets, in place', async () => {
		const editor = mount();
		const view = viewOf(editor);
		select(view, 2);
		type(view, 'X');
		const blocks = structuredClone(editor.documentModel!.blocks);
		(blocks[1] as { runs: TextRun[] }).runs[0]!.italic = true;
		editor.applyDocumentModel({ ...editor.documentModel!, blocks });
		expect(viewOf(editor)).toBe(view);
		expect(shown(view.state.doc)).toContain('centre[italic]');
		undo(view.state, view.dispatch);
		expect(view.state.doc.textContent).toBe('plain bold tailcentreitem');
		await new Promise((done) => setTimeout(done, 20));
		expect(notices(editor)).toEqual([]);
	});

	it('keeps the formatting at a caret, whichever way a shortcut changes it', async () => {
		const editor = mount();
		const view = viewOf(editor);
		for (const at of [9, 2]) {
			select(view, at);
			key(view, 'b', { ctrlKey: true });
			type(view, 'X');
		}
		expect(shown(view.state.doc)).toContain('pXlain [] boXld[bold]');
		await vi.waitFor(() => expect(notices(editor)).toEqual([REASON]));
	});

	it('starts no list while typing, and says nothing', async () => {
		const editor = mount([p('a', [])]);
		type(viewOf(editor), '- x');
		expect(shown(viewOf(editor).state.doc)).toBe('¶[null,null,null,"",null] - x[]');
		await new Promise((done) => setTimeout(done, 20));
		expect(notices(editor)).toEqual([]);
	});

	it('inserts a caption without direct formatting', () => {
		const editor = mount();
		const options = {
			label: 'Figure',
			labelText: 'Figure',
			text: 'it',
			position: 'above',
		} as const;
		expect(insertCaption(viewOf(editor), options)).toBe(true);
		expect(shown(viewOf(editor).state.doc)).toContain('Figure [] 1[field] : it[]');
	});

	it('gives pasted text the formatting at the caret and pasted paragraphs none', () => {
		const editor = mount();
		const view = viewOf(editor);
		select(view, 9);
		view.pasteText('X');
		expect(shown(view.state.doc)).toContain('boXld[bold]');
		select(view, 2);
		pastePayload(view, { html: '<p><b>B</b></p>', text: 'B' }, 'source');
		expect(shown(view.state.doc)).toContain('pBlain []');
		select(view, find(view, 'ntre'));
		view.pasteHTML('<p>one</p><p style="text-align:right"><i>two</i></p><p>three</p>');
		expect(view.state.doc.textContent).toContain('ceonetwothreentre');
		expect(shown(view.state.doc)).not.toMatch(/right|italic/u);
	});

	it('keeps the formatting of text dragged within the document', () => {
		const view = viewOf(mount());
		const slice = view.state.doc.slice(7, 11);
		const dropped = () => {
			let result: Slice = slice;
			view.someProp('transformPasted', (change) => void (result = change(result, view, false)));
			return result.content.firstChild!.marks.map((mark) => mark.type.name);
		};
		expect(dropped()).toEqual([]);
		view.dragging = { slice, move: true };
		expect(dropped()).toEqual(['bold']);
	});

	it('does not replace formatting, also outside the body', () => {
		const editor = mount(mixed(), withHeader());
		const search = new SearchController(() => viewOf(editor));
		search.search('plain', {});
		expect(search.replaceAll('plain', { bold: true } as never)).toBe(0);
		expect(search.replaceAll('simple')).toBe(1);
	});

	it('leaves locked character styles out of the picker', () => {
		const style = (id: string, locked: boolean) => ({
			...{ id, name: id, type: 'character', locked, formatting: {} },
		});
		const editor = mount(mixed(), {
			characterStyles: {
				styles: { Free: style('Free', false), Held: style('Held', true) },
				docDefaults: {},
				warnings: [],
			} as never,
		});
		const picker = editor.shadowRoot!.querySelector<HTMLSelectElement>('[data-character-styles]')!;
		expect([...picker.options].map((option) => option.value)).toEqual(['', 'Free']);
	});
});

function withHeader(): Partial<DocumentModel> {
	let id = 0;
	const { blocks: _body, ...model } = withBlankHeaderFooter(
		{ ...createDocument(), blocks: mixed() },
		'headers',
		() => `h${++id}`,
	);
	model.sections![0]!.headers!.default!.blocks = [p('h', [{ text: 'head' }])];
	return model;
}

describe('other text under formatting protection', () => {
	it('guards headers and notes like the body', async () => {
		const editor = mount(mixed(), withHeader());
		const root = editor.shadowRoot!;
		const slot = [...root.querySelectorAll('.dve-header-footer-slot')].find((el) =>
			el.textContent!.includes('head'),
		)!;
		slot.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		const header = coreOf(editor).parts.activeView()!;
		select(header, 1, 5);
		key(header, 'b', { ctrlKey: true });
		expect(shown(header.state.doc)).toContain('head[]');
		await vi.waitFor(() => expect(notices(editor)).toEqual([REASON]));
		select(header, 5);
		type(header, 'er');
		expect(header.state.doc.textContent).toBe('header');
		coreOf(editor).parts.closeOpenStory();

		select(viewOf(editor), 3);
		key(viewOf(editor), 'f', { ctrlKey: true, altKey: true });
		const note = coreOf(editor).parts.activeView()!;
		type(note, 'note');
		select(note, 1, 5);
		key(note, 'b', { ctrlKey: true });
		expect(shown(note.state.doc)).not.toContain('bold');
		expect(note.state.doc.textContent).toContain('note');
	});
});

describe('collaboration under formatting protection', () => {
	it('keeps two Yjs peers equal when one refuses an edit', async () => {
		const hub = createMemoryHub();
		const peers = ['Ada', 'Bob'].map((name) => {
			const session = createCollabSession({
				roomId: 'limited',
				provider: transportProvider({ transport: hub.createTransport('limited') }),
				user: { name },
				heartbeatMs: 0,
				teardown: false,
			});
			sessions.push(session);
			return { session, editor: mount(mixed(), {}, name === 'Ada') };
		});
		const [ada, bob] = peers as [(typeof peers)[0], (typeof peers)[0]];
		ada.editor.startYjsCollaboration(ada.session, {
			documentId: 'source',
			initializeIfEmpty: true,
		});
		bob.editor.startYjsCollaboration(bob.session, { documentId: 'source' });
		const [a, b] = [viewOf(ada.editor), viewOf(bob.editor)];
		const equal = () => expect(shown(a.state.doc)).toBe(shown(b.state.doc));
		select(a, 1, 4);
		key(a, 'b', { ctrlKey: true });
		expect(shown(a.state.doc)).toContain('plain []');
		equal();
		// Bob's editor holds no protection, so what it formats reaches Ada as it is.
		b.dispatch(b.state.tr.addMark(1, 4, b.state.schema.mark('italic')));
		expect(shown(a.state.doc)).toContain('pla[italic]');
		b.dispatch(b.state.tr.setNodeAttribute(0, 'align', 'right'));
		expect(a.state.doc.firstChild!.attrs.align).toBe('right');
		select(a, 5);
		type(a, 'x');
		key(a, 'Enter');
		key(a, 'z', { ctrlKey: true });
		equal();
		for (const { editor } of peers) editor.stopCollaboration(true);
	});

	it('applies formatting that arrives as steps', () => {
		const [a, b] = [mount(), mount(mixed(), {}, false)] as const;
		const authority = new CollaborationAuthority({
			sessionId: 's',
			doc: modelToDoc(a.documentModel!),
		});
		a.startCollaboration({ sessionId: 's', clientId: 'a' });
		b.startCollaboration({ sessionId: 's', clientId: 'b' });
		const { tr, schema } = viewOf(b).state;
		viewOf(b).dispatch(tr.addMark(1, 4, schema.mark('italic')));
		const result = authority.submit(b.getPendingCollaboration());
		if (result.status === 'rejected') throw new Error(result.reason);
		for (const editor of [a, b]) expect(editor.receiveCollaboration(result.batch)).toBe('applied');
		expect(shown(viewOf(a).state.doc)).toContain('pla[italic]');
		expect(shown(viewOf(a).state.doc)).toBe(shown(viewOf(b).state.doc));
	});
});
