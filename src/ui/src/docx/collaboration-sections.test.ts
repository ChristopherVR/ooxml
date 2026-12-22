// @vitest-environment jsdom
// Headers, footers, page setup, section breaks and table rows that two people of a Yjs room or a step
// session change while apart.
import { afterEach, describe, expect, it } from 'vitest';
import * as Y from 'yjs';
import {
	createCollabSession,
	createMemoryHub,
	transportProvider,
	type CollabSession,
} from 'ooxml-core/collab';
import {
	createDocument,
	validateDocumentModel,
	type Block,
	type SectionProperties,
} from 'ooxml-core/docx';
import { TextSelection } from 'prosemirror-state';
import { createCollaborationAuthority, DocxEditorElement } from './index';
import type { EditorCore } from './editor-core';
import { editorBindings } from './editor-commands';
import { headerFooterTransaction } from './parts-story-writes';
import { canExecuteTableCommand, executeTableCommand } from './table-commands';

const editors: DocxEditorElement[] = [];
const sessions: CollabSession[] = [];
afterEach(() => {
	for (const editor of editors.splice(0)) {
		editor.stopCollaboration(true);
		editor.remove();
	}
	for (const session of sessions.splice(0)) session.destroy();
});
const coreOf = (editor: DocxEditorElement) => (editor as unknown as { core: EditorCore }).core;
const viewOf = (editor: DocxEditorElement) => coreOf(editor).view!;
const sectionsOf = (editor: DocxEditorElement): SectionProperties[] =>
	editor.documentModel!.sections!;

function mount(): DocxEditorElement {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	const cell = (text: string) => ({
		paragraphs: [{ type: 'paragraph' as const, id: text, runs: [{ text }] }],
	});
	editor.documentModel = {
		...createDocument(),
		blocks: [
			...['p1', 'p2', 'p3'].map((id) => ({
				type: 'paragraph' as const,
				id,
				runs: [{ text: id }],
			})),
			{ type: 'table', id: 't1', rows: [[cell('one'), cell('two')]] },
			{ type: 'paragraph', id: 'p4', runs: [{ text: 'p4' }] },
		],
	};
	return editor;
}

function pair() {
	let online = true;
	const hub = createMemoryHub({ filter: () => online });
	const enter = (id: number) => {
		const doc = new Y.Doc();
		doc.clientID = id;
		const session = createCollabSession({
			doc,
			roomId: 'sections',
			provider: transportProvider({ transport: hub.createTransport('sections') }),
			user: { name: `user ${id}` },
			heartbeatMs: 0,
			teardown: false,
		});
		sessions.push(session);
		return session;
	};
	const [first, second] = [enter(1), enter(2)];
	const [a, b] = [mount(), mount()];
	a.startYjsCollaboration(first, { documentId: 'source', initializeIfEmpty: true });
	b.startYjsCollaboration(second, { documentId: 'source' });
	online = false;
	return {
		a,
		b,
		async meet() {
			online = true;
			for (let round = 0; round < 3; round++) {
				a.resyncCollaboration();
				b.resyncCollaboration();
				await Promise.resolve();
			}
			for (const name of ['sections', 'sectionParts'])
				expect(viewOf(a).state.doc.attrs[name]).toBe(viewOf(b).state.doc.attrs[name]);
			online = false;
		},
	};
}

const caretIn = (editor: DocxEditorElement, id: string) => {
	const view = viewOf(editor);
	view.state.doc.descendants((node, pos) => {
		if (node.attrs.id === id && node.isTextblock)
			view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, pos + 1)));
	});
};
const text = (value: string): Block[] => [
	{ type: 'paragraph', id: `${value}-p`, runs: [{ text: value }] },
];
function write(editor: DocxEditorElement, kind: 'headers' | 'footers', value: string, section = 0) {
	const view = viewOf(editor);
	view.dispatch(
		headerFooterTransaction(
			view.state,
			editor.documentModel!,
			kind,
			'default',
			section,
			text(value),
		),
	);
}
const shown = (editor: DocxEditorElement, kind: 'headers' | 'footers', section = 0) => {
	const block = sectionsOf(editor)[section]?.[kind]?.default?.blocks[0];
	return block?.type === 'paragraph' ? block.runs.map((run) => run.text).join('') : undefined;
};

describe('two people apart in a room', () => {
	it('keep the header and the footer each wrote, and undo takes back only their own', async () => {
		const { a, b, meet } = pair();
		write(a, 'headers', 'by Ada');
		write(b, 'footers', 'by Bob');
		await meet();
		for (const editor of [a, b])
			expect([shown(editor, 'headers'), shown(editor, 'footers')]).toEqual(['by Ada', 'by Bob']);
		const view = viewOf(a);
		editorBindings['Mod-z']!(view.state, view.dispatch, view);
		await meet();
		for (const editor of [a, b])
			expect([shown(editor, 'headers'), shown(editor, 'footers')]).toEqual([undefined, 'by Bob']);
	});

	it('name the new parts apart', async () => {
		const { a, b, meet } = pair();
		for (const editor of [a, b]) {
			caretIn(editor, 'p1');
			coreOf(editor).pages.insertSectionBreak('nextPage');
		}
		await meet();
		write(a, 'headers', 'by Ada', 0);
		coreOf(b).pages.changeHeaderFooter((model) => ({
			...model,
			sections: model.sections!.map((section, index) =>
				index ? { ...section, headers: { default: { blocks: text('by Bob') } } } : section,
			),
		}));
		await meet();
		for (const editor of [a, b])
			expect([shown(editor, 'headers', 0), shown(editor, 'headers', 1)]).toEqual([
				'by Ada',
				'by Bob',
			]);
	});

	it('keep both section breaks in the order of the text, and both page settings', async () => {
		const { a, b, meet } = pair();
		caretIn(a, 'p3');
		coreOf(a).pages.insertSectionBreak('nextPage');
		caretIn(b, 'p1');
		coreOf(b).pages.insertSectionBreak('continuous');
		await meet();
		for (const editor of [a, b])
			expect(sectionsOf(editor).map((section) => section.endsAtBlockId)).toEqual([
				'p1',
				'p3',
				expect.any(String),
			]);
		caretIn(a, 'p4');
		caretIn(b, 'p4');
		coreOf(a).pages.applyColumns({ count: 2, equalWidth: true });
		coreOf(b).pages.changePageSetup('orientation', 'landscape');
		await meet();
		for (const editor of [a, b]) {
			const last = sectionsOf(editor).at(-1)!;
			expect([last.columns.count, last.orientation]).toEqual([2, 'landscape']);
		}
	});

	it('leave an open header open, with what the other wrote in it', async () => {
		const { a, b, meet } = pair();
		write(a, 'headers', 'start');
		await meet();
		const slot = a.shadowRoot!.querySelector('.dve-header-footer-slot[data-slot="default"]')!;
		slot.dispatchEvent(new MouseEvent('dblclick', { bubbles: true }));
		const open = coreOf(a).parts.activeView()!;
		expect(open).toBeTruthy();
		write(b, 'headers', 'start and more');
		await meet();
		expect(coreOf(a).parts.activeView()).toBe(open);
		expect(open.state.doc.textContent).toBe('start and more');
	});

	it('add rows to one table while the other types in it, and nothing else', async () => {
		const { a, b, meet } = pair();
		caretIn(a, 'one');
		caretIn(b, 'two');
		expect(executeTableCommand(viewOf(a), 'rowAfter')).toBe(true);
		expect(executeTableCommand(viewOf(b), 'rowBefore')).toBe(true);
		viewOf(b).dispatch(viewOf(b).state.tr.insertText('typed '));
		await meet();
		for (const editor of [a, b]) {
			const table = viewOf(editor).state.doc.child(3);
			expect(table.childCount).toBe(3);
			expect(table.textContent).toBe('onetyped two');
			for (const command of ['deleteRow', 'columnAfter', 'mergeCells', 'deleteTable'] as const)
				expect(canExecuteTableCommand(viewOf(editor), command)).toBe(false);
		}
	});

	it('records an added row as a tracked insertion', async () => {
		const { a, b, meet } = pair();
		caretIn(a, 'one');
		viewOf(a).dispatch(viewOf(a).state.tr.setDocAttribute('trackChanges', true));
		executeTableCommand(viewOf(a), 'rowAfter');
		await meet();
		for (const editor of [a, b])
			expect(viewOf(editor).state.doc.child(3).child(1).attrs.properties.revision.kind).toBe(
				'insert',
			);
	});
});

/** The same two in a step session, whose server takes the steps of `first` before the other's. */
function stepPair(first: 0 | 1) {
	const [a, b] = [mount(), mount()];
	const authority = createCollaborationAuthority(a.documentModel!, { sessionId: 'sections' });
	a.startCollaboration({ sessionId: 'sections', clientId: 'a' });
	b.startCollaboration({ sessionId: 'sections', clientId: 'b' });
	return {
		a,
		b,
		async meet() {
			for (let round = 0; round < 6; round++)
				for (const sender of first ? [b, a] : [a, b]) {
					const batch = sender.getPendingCollaboration();
					if (!batch) continue;
					const result = authority.submit(batch);
					if (result.status === 'rejected') throw new Error(result.reason);
					for (const editor of [a, b])
						expect(editor.receiveCollaboration(result.batch)).toBe('applied');
				}
			expect([a, b].map((editor) => editor.getPendingCollaboration())).toEqual([null, null]);
			expect(viewOf(a).state.doc.eq(viewOf(b).state.doc)).toBe(true);
		},
	};
}

describe.each([
	['a room', pair],
	['a step session, Ada first', () => stepPair(0)],
	['a step session, Bob first', () => stepPair(1)],
])('two people apart in %s', (_name, start) => {
	it('keep the text of a header beside a section break, and undo of it', async () => {
		const { a, b, meet } = start();
		write(a, 'headers', 'old');
		await meet();
		caretIn(a, 'p1');
		coreOf(a).pages.insertSectionBreak('nextPage');
		write(b, 'headers', 'new');
		await meet();
		for (const editor of [a, b])
			expect([0, 1].map((section) => shown(editor, 'headers', section))).toEqual(['new', 'new']);
		const view = viewOf(b);
		editorBindings['Mod-z']!(view.state, view.dispatch, view);
		await meet();
		for (const editor of [a, b])
			expect([0, 1].map((section) => shown(editor, 'headers', section))).toEqual(['old', 'old']);
	});

	it('keep a header and a footer', async () => {
		const { a, b, meet } = start();
		write(a, 'headers', 'by Ada');
		write(b, 'footers', 'by Bob');
		await meet();
		for (const editor of [a, b])
			expect([shown(editor, 'headers'), shown(editor, 'footers')]).toEqual(['by Ada', 'by Bob']);
	});

	it('keep the first page setting of each in a new document', async () => {
		const { a, b, meet } = start();
		coreOf(a).pages.changePageSetup('orientation', 'landscape');
		coreOf(b).pages.changePageSetup('verticalAlign', 'center');
		await meet();
		for (const editor of [a, b]) {
			const [section] = sectionsOf(editor);
			expect([section!.orientation, section!.verticalAlign]).toEqual(['landscape', 'center']);
			const { page } = editor.documentModel!;
			expect(page.width).toBeGreaterThan(page.height);
		}
	});

	it('have one page where each set another', async () => {
		const { a, b, meet } = start();
		coreOf(a).pages.changePageSetup('orientation', 'landscape');
		coreOf(b).pages.changePageSetup('size', 'legal');
		await meet();
		const agree = () => {
			for (const editor of [a, b]) {
				const [section] = sectionsOf(editor);
				const { page } = editor.documentModel!;
				expect([page.width * 15, page.height * 15]).toEqual([
					section!.pageWidthTwips,
					section!.pageHeightTwips,
				]);
			}
		};
		agree();
		const view = viewOf(a);
		editorBindings['Mod-z']!(view.state, view.dispatch, view);
		await meet();
		agree();
	});

	it('leave a wrong value in the body out of what each saves, and nothing else', async () => {
		const { a, b, meet } = start();
		const { state, dispatch } = viewOf(a);
		dispatch(
			state.tr
				.setNodeAttribute(0, 'tabStops', 'x')
				.setNodeAttribute(0, 'spacingBeforeTwips', 'wide')
				.setNodeAttribute(0, 'align', 'center'),
		);
		await meet();
		for (const editor of [a, b]) {
			const model = editor.documentModel!;
			expect(model.blocks[0]).toMatchObject({ align: 'center', runs: [{ text: 'p1' }] });
			expect(model.blocks[0]).not.toHaveProperty('tabStops');
			expect(validateDocumentModel(model)).toEqual([]);
		}
	});

	it('keep a new row and what the other types in the table', async () => {
		const { a, b, meet } = start();
		caretIn(a, 'one');
		caretIn(b, 'two');
		executeTableCommand(viewOf(a), 'rowAfter');
		viewOf(b).dispatch(viewOf(b).state.tr.insertText('typed '));
		await meet();
		for (const editor of [a, b]) {
			const table = viewOf(editor).state.doc.child(3);
			expect([table.childCount, table.textContent]).toEqual([2, 'onetyped two']);
		}
	});
});

it('says once that something of a co-author was left out', async () => {
	const { a, b, meet } = pair();
	const warnings: string[] = [];
	b.addEventListener('document-warning', (event) =>
		warnings.push((event as CustomEvent<string>).detail),
	);
	const send = async (width: number) => {
		const attributes = viewOf(a).state.doc.attrs;
		const [layout] = JSON.parse(String(attributes.sections ?? '[{}]'));
		viewOf(a).dispatch(
			viewOf(a).state.tr.setDocAttribute(
				'sections',
				JSON.stringify([{ ...layout, pageWidthTwips: 'wide', marginLeftTwips: width }]),
			),
		);
		await meet();
	};
	coreOf(a).pages.changePageSetup('orientation', 'landscape');
	await meet();
	await send(700);
	await send(800);
	await new Promise((resolve) => setTimeout(resolve, 50));
	expect(warnings).toHaveLength(1);
});
