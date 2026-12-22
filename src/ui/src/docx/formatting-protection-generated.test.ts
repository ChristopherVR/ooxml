// @vitest-environment jsdom
// Content the editor generates (check box glyphs, tables of contents, field results and so on)
// under "Limit formatting to a selection of styles": it brings its own formatting, the user none.
import { describe, expect, it, vi } from 'vitest';
import { Slice, type Node } from 'prosemirror-model';
import type { EditorView } from 'prosemirror-view';
import type { Block, ContentControl, DocumentModel, TextRun } from 'ooxml-core/docx';
import { loadMailMergeStationery, mailMergeAddressBlock } from 'ooxml-core/docx/mail-merge';
import {
	chooseDate,
	chooseListItem,
	deleteToPlaceholder,
	insertContentControl,
	loadWordReferences,
	runToInlineNodes,
	toggleCheckboxControl,
} from 'ooxml-core/docx/ui';
import { updateBodyFields } from './body-fields';
import { insertCaption } from './caption-commands';
import { insertCoverPage } from './cover-page';
import { insertCrossReference } from './cross-reference-commands';
import { insertEquation } from './equation-commands';
import { insertPlainText } from './insert-text-commands';
import type { DocxEditorElement } from './index';
import { applyDocument } from './mailings/stationery';
import { insertGlossaryEntry } from './quick-parts-commands';
import { changeReferenceTables, inlineReference } from './references/edits';
import { insertTableOfContents, updateTableOfContents } from './toc-commands';
import {
	coreOf,
	find,
	key,
	mixed,
	mount,
	notices,
	p,
	REASON,
	select,
	viewOf,
	setUpLimitedEditors,
} from './__fixtures__/limited-editor';

setUpLimitedEditors();

/** The whole document, without the ids and bookmark names that differ from run to run. */
const exact = (doc: Node) =>
	JSON.stringify(doc.toJSON().content, (name, value) => (name === 'id' ? undefined : value))
		.replace(/_(?:Ref|Toc)\d+/gu, '_mark')
		.replace(/\\*"(?:id|date|dateUtc)\\*":\\*"[^"\\]*\\*"/gu, '');

type Act = (view: EditorView, editor: DocxEditorElement) => unknown;
interface Case {
	blocks?: Block[];
	rest?: Partial<DocumentModel>;
	act: Act;
}

const control = (extra: Partial<ContentControl>): ContentControl =>
	({ id: '5', level: 'inline', kind: 'checkbox', checked: false, ...extra }) as ContentControl;
const held = (contentControl: ContentControl, run: TextRun): Block =>
	p('k', [{ text: 'a ' }, { ...run, contentControl }, { text: ' z' }]);
const send = (view: EditorView, tr: Parameters<EditorView['dispatch']>[0] | undefined) => {
	expect(tr).toBeTruthy();
	view.dispatch(tr!);
};
const toggle: Act = (view) => send(view, toggleCheckboxControl(view.state, '5'));
const GLYPHS = {
	checkedGlyph: { code: '00FE', font: 'Wingdings' },
	uncheckedGlyph: { code: '2610', font: 'MS Gothic' },
};
const headings = (): Block[] => [
	p('e', []),
	p('h', [{ text: 'One' }], { style: 'Heading1' } as Partial<Block>),
	p('i', [{ text: 'Two' }], { style: 'Heading2' } as Partial<Block>),
	p('z', [{ text: 'end' }]),
];
const field = (instr: string, text: string): TextRun => ({ text, field: { instr, simple: true } });
const host = (view: EditorView, editor: DocxEditorElement) => ({
	view: () => view,
	model: () => coreOf(editor).model,
	reportError: (error: Error) => {
		throw error;
	},
});
const insertToc: Act = (view, editor) => {
	select(view, 1);
	insertTableOfContents(view, coreOf(editor).model);
};
const lockedStyle = (type: 'paragraph' | 'character', id: string, name: string) =>
	({
		[`${type}Styles`]: {
			styles: { [id]: { id, name, type, locked: true, formatting: {} } },
			docDefaults: {},
			warnings: [],
		},
	}) as unknown as Partial<DocumentModel>;
const references = await loadWordReferences();
const { addEnvelope, createLabels } = await loadMailMergeStationery();
const table =
	(kind: 'INDEX' | 'TOA' | 'BIBLIOGRAPHY', instruction: string): Act =>
	(view, editor) => {
		const { tr } = view.state;
		const made = changeReferenceTables(references, tr, coreOf(editor).model, {
			...{ kind, instruction, empty: 'None', locale: 'en', heading: 'Works' },
			bibliography: {
				style: 'APA',
				sources: [{ tag: 'Doe20', type: 'Book', fields: { Title: 'Field studies' } }],
			},
		} as Parameters<typeof changeReferenceTables>[3]);
		expect(made).toBe(true);
		view.dispatch(tr);
	};
const entries = (): Block[] => [
	p('e', []),
	p('x', [
		{ text: 'term' },
		...references.referenceFieldRuns('XE "term:part" \\b'),
		...references.referenceFieldRuns('TA \\l "Doe v. Roe" \\s "Doe" \\c 1'),
	]),
];

/** What the editor generates goes in as it does without the protection. */
const GENERATED: Record<string, Case> = {
	'a new check box': {
		act: (view) => {
			select(view, 3);
			send(view, insertContentControl(view.state, 'checkbox'));
		},
	},
	'a check box without a font, ticked and cleared': {
		blocks: [held(control({}), { text: '☐' })],
		act: (view, editor) => {
			toggle(view, editor);
			toggle(view, editor);
		},
	},
	'a check box whose glyphs have different fonts': {
		blocks: [held(control(GLYPHS), { text: '☐', fontFamily: 'MS Gothic', bold: true })],
		act: toggle,
	},
	'a temporary check box': {
		blocks: [held(control({ ...GLYPHS, temporary: true }), { text: '☐' })],
		act: toggle,
	},
	'a placeholder in a locked style': {
		rest: lockedStyle('character', 'PlaceholderText', 'Placeholder Text'),
		act: (view) => {
			select(view, 3);
			send(view, insertContentControl(view.state, 'text'));
		},
	},
	'a control emptied to its placeholder': {
		blocks: [held(control({ kind: 'text' }), { text: 'v' })],
		rest: lockedStyle('character', 'PlaceholderText', 'Placeholder Text'),
		act: (view) => {
			select(view, 3, 4);
			send(view, deleteToPlaceholder(view.state, 'backward'));
		},
	},
	'a date and a list entry': {
		blocks: [
			held(control({ kind: 'date', showingPlaceholder: true }), {
				text: 'Pick',
				style: 'PlaceholderText',
			}),
			p('l', [
				{
					text: 'Pick',
					italic: true,
					contentControl: control({
						...{ id: '6', kind: 'dropDownList', items: [{ display: 'Red', value: 'r' }] },
					}),
				},
			]),
		],
		act: (view) => {
			send(view, chooseDate(view.state, '5', new Date(2026, 0, 2)));
			send(view, chooseListItem(view.state, '6', 0));
		},
	},
	'a table of contents': { blocks: headings(), act: insertToc },
	'a table of contents in locked styles': {
		blocks: headings(),
		rest: lockedStyle('paragraph', 'TOC1', 'toc 1'),
		act: insertToc,
	},
	'an empty table of contents': { blocks: [p('e', [])], act: insertToc },
	'a table of figures': {
		blocks: [
			p('e', []),
			p('c', [{ text: 'Figure ' }, field(' SEQ Figure \\* ARABIC ', '1'), { text: ': Map' }]),
		],
		act: (view, editor) => {
			select(view, 1);
			insertTableOfContents(view, coreOf(editor).model, undefined, 3, 'Figure');
		},
	},
	'an index': { blocks: entries(), act: table('INDEX', 'INDEX \\e "\t" \\h "A"') },
	'a table of authorities': { blocks: entries(), act: table('TOA', 'TOA \\c 1 \\p \\h') },
	'a bibliography': { blocks: entries(), act: table('BIBLIOGRAPHY', 'BIBLIOGRAPHY') },
	'a citation': {
		act: (view) => {
			const { tr } = view.state;
			inlineReference(tr, 3, 3, references.referenceFieldRuns('CITATION Doe20', [{ text: '(D)' }]));
			view.dispatch(tr);
		},
	},
	'an error in a formula': {
		blocks: [p('f', [field(' =1/0 ', '3')])],
		act: (view, editor) => updateBodyFields(view, host(view, editor), 'en'),
	},
	'a result formatted like its code': {
		blocks: [
			p('h', [{ text: 'One' }], { style: 'Heading1' } as Partial<Block>),
			p('f', [
				{ text: '', fieldChar: 'begin' },
				{ text: '', fieldCode: ' STYLEREF "heading 1" \\* CHARFORMAT ', bold: true },
				{ text: '', fieldChar: 'separate' },
				{ text: 'Old', field: { instr: 'STYLEREF "heading 1" \\* CHARFORMAT' } },
				{ text: '', fieldChar: 'end' },
			]),
		],
		act: (view, editor) => updateBodyFields(view, host(view, editor), 'en'),
	},
	'a cover page': {
		act: (view) =>
			insertCoverPage(view, { title: 'T', subtitle: 'S', author: 'A', date: 'D' }, 'Title'),
	},
	'an envelope': {
		act: (_view, editor) => {
			const core = coreOf(editor);
			applyDocument(
				core,
				addEnvelope(core.model, { size: 'dl', delivery: 'Ada\nParis', returnAddress: 'Me' }),
			);
		},
	},
	'a sheet of labels': {
		act: (_view, editor) => {
			const core = coreOf(editor);
			applyDocument(core, {
				...core.model,
				...createLabels({ product: '5160', text: 'Same' }),
			});
		},
	},
	'merge fields': {
		act: (view) => {
			select(view, 9);
			const { schema, tr } = view.state;
			view.dispatch(
				tr.insert(
					9,
					mailMergeAddressBlock({}).flatMap((r) => runToInlineNodes(r, schema)),
				),
			);
		},
	},
	'a cross-reference, a date and equations': {
		act: (view) => {
			select(view, 9);
			insertCrossReference(view, { label: '', pos: 0, id: 'a', text: 'plain' }, 'text', () => '1');
			select(view, find(view, 'ntre'));
			insertPlainText(view, '1 May');
			expect(insertEquation(view, 'x^2')).toBe('done');
			key(view, 'Enter');
			expect(insertEquation(view, 'x^2')).toBe('done');
		},
	},
};

describe('generated content under formatting protection', () => {
	for (const trackChanges of [false, true])
		for (const [name, { blocks = mixed(), rest, act }] of Object.entries(GENERATED))
			it(`${name}${trackChanges ? ' with Track Changes' : ''}`, async () => {
				const results: string[] = [];
				for (const limited of [false, true]) {
					const editor = mount(structuredClone(blocks), { trackChanges, ...rest }, limited);
					const before = exact(viewOf(editor).state.doc);
					await act(viewOf(editor), editor);
					results.push(exact(viewOf(editor).state.doc));
					expect(results.at(-1)).not.toBe(before);
					expect(notices(editor)).toEqual([]);
				}
				expect(results[1]).toBe(results[0]);
			});

	it('updates a table of contents with the other fields of the document', async () => {
		const editor = mount([
			...headings(),
			p('r', [field(' REF mark ', 'old'), { text: ' ' }, field(' PAGEREF mark ', '9')]),
			p('m', [{ text: 'Marked' }], { bookmarks: ['mark'] } as Partial<Block>),
		]);
		const view = viewOf(editor);
		insertToc(view, editor);
		const at = find(view, 'end');
		view.dispatch(view.state.tr.insertText('Three', at, at + 3));
		select(view, at);
		view.dispatch(view.state.tr.setNodeAttribute(at - 1, 'style', 'Heading1'));
		await updateBodyFields(view, host(view, editor), 'en');
		const text = view.state.doc.textContent;
		expect(text.match(/Three/gu)).toHaveLength(2);
		expect(text).toContain('Marked 1');
		// Again with nothing but its formatting to renew.
		expect(updateTableOfContents(view, coreOf(editor).model)).toBe(true);
		expect(notices(editor)).toEqual([]);
	});

	it('inserts a building block without its direct formatting', () => {
		const editor = mount();
		const view = viewOf(editor);
		select(view, find(view, 'ntre'));
		const entry = {
			...{ name: 'B', gallery: 'quickParts', category: 'General' },
			blocks: [
				p('1', [{ text: 'one', italic: true }], { align: 'right' } as Partial<Block>),
				p('2', [{ text: 'two' }]),
			],
		} as unknown as Parameters<typeof insertGlossaryEntry>[2];
		expect(insertGlossaryEntry(view, coreOf(editor).model, entry)).toBe(true);
		expect(view.state.doc.textContent).toContain('onetwo');
		expect(exact(view.state.doc)).not.toMatch(/"italic"|"right"/u);
	});
});

describe('formatting that only looks generated', () => {
	const refused = async (blocks: Block[] | undefined, act: Act) => {
		const editor = mount(blocks);
		const { doc } = viewOf(editor).state;
		await act(viewOf(editor), editor);
		expect(exact(viewOf(editor).state.doc)).toBe(exact(doc));
		await vi.waitFor(() => expect(notices(editor)).toEqual([REASON]));
	};

	it('refuses another font on a check box', () =>
		refused([held(control({}), { text: '☐' })], (view) => {
			const { schema, tr } = view.state;
			view.dispatch(
				tr.addMark(
					3,
					4,
					schema.marks.font!.create({ family: 'Wingdings', size: null, color: null }),
				),
			);
		}));

	it('refuses the paragraphs of a table of contents in an edit of the user', () =>
		refused(headings(), (view, editor) => {
			const other = mount(headings());
			insertToc(viewOf(other), other);
			const generated = viewOf(other).state.doc.firstChild!;
			expect(generated.attrs.tabStops).toBeTruthy();
			other.remove();
			void editor;
			view.dispatch(view.state.tr.insert(0, generated));
		}));

	it('refuses a caption in a locked style, whole', async () => {
		const editor = mount(mixed(), lockedStyle('paragraph', 'Caption', 'caption'));
		const { doc } = viewOf(editor).state;
		insertCaption(viewOf(editor), {
			...{ label: 'Figure', labelText: 'Figure', text: '', position: 'below' },
			style: 'Caption',
		} as Parameters<typeof insertCaption>[1]);
		expect(exact(viewOf(editor).state.doc)).toBe(exact(doc));
		await vi.waitFor(() => expect(notices(editor)).toEqual([REASON]));
	});

	it('refuses formatting added to the edit that inserts generated content', () =>
		refused([held(control({}), { text: '☐' })], (view) => {
			const tr = toggleCheckboxControl(view.state, '5')!;
			view.dispatch(tr.addMark(1, 2, view.state.schema.mark('bold')));
		}));

	it('takes the tab stops off a pasted table of contents', () => {
		const other = mount(headings());
		insertToc(viewOf(other), other);
		const slice = new Slice(viewOf(other).state.doc.slice(0, 30).content, 0, 0);
		const view = viewOf(mount());
		let pasted = slice;
		view.someProp('transformPasted', (change) => void (pasted = change(pasted, view, false)));
		expect(pasted.content.firstChild!.attrs.tabStops ?? null).toBeNull();
	});
});
