// @vitest-environment jsdom
// The content control commands keep the bookmarks, comments and editable ranges around what they
// replace, and undoing one in a step session leaves a co-author's edits alone.
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { loadDocx, type Block, type GlossaryEntry } from 'ooxml-core/docx';
import { chooseListItem, commentIdsFromNode } from 'ooxml-core/docx/ui';
import { undo } from 'prosemirror-history';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { CollaborationAuthority, type DocxEditorElement } from './index';
import './index';
import { bookmarkRanges } from './bookmark-commands';
import { modelToDoc } from './model-adapter';
import { readBytes } from './picture-commands';
import type { RibbonAction } from './ribbon-action';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (content: string) => `<w:p>${content}</w:p>`;
const sdt = (id: number, properties: string, content: string) =>
	`<w:sdt><w:sdtPr><w:id w:val="${id}"/>${properties}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const marked = (content: string) =>
	`<w:bookmarkStart w:id="1" w:name="mark"/>${content}<w:bookmarkEnd w:id="1"/>`;
const editable = (content: string) =>
	`<w:permStart w:id="5" w:edGrp="everyone"/>${content}<w:permEnd w:id="5"/>`;
const gallery = sdt(
	7,
	'<w:showingPlcHdr/><w:docPartList><w:docPartGallery w:val="Quick Parts"/></w:docPartList>',
	run('Pick'),
);
const item = (id: number, text: string) => sdt(id, '<w15:repeatingSectionItem/>', p(run(text)));

/** The text between each pair of an editable range's markers, a picture as `*`. */
const savedOpen = (xml: string) =>
	[...xml.matchAll(/<w:permStart [^>]*w:id="(\d+)"[^>]*>(.*?)<w:permEnd [^>]*w:id="\1"/gs)].map(
		([, , inside]) =>
			[...inside!.matchAll(/<w:t(?: [^>]*)?>([^<]*)<|<w:drawing>/g)]
				.map(([, part = '*']) => part)
				.join(''),
	);

const editors: DocxEditorElement[] = [];
const internals = (editor: DocxEditorElement) =>
	editor as unknown as { view: EditorView; core: import('./editor-core').EditorCore };
const viewOf = (editor: DocxEditorElement) => internals(editor).view;
afterEach(() => {
	for (const editor of editors.splice(0)) editor.remove();
});

const text = (value: string): Block => ({ type: 'paragraph', id: value, runs: [{ text: value }] });
const entry = (name: string, blocks: Block[]): GlossaryEntry => ({
	name,
	gallery: 'docParts',
	category: 'General',
	blocks,
});
const table: Block = {
	type: 'table',
	id: 't',
	rows: [[{ paragraphs: [text('cell') as never] }]],
};

async function open(body: string) {
	const zip = new JSZip();
	zip.file(
		'[Content_Types].xml',
		'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>',
	);
	zip.file(
		'_rels/.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
	);
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}" xmlns:w15="${W15}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	const bytes = await zip.generateAsync({ type: 'uint8array' });
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	await editor.load(bytes);
	const { core } = internals(editor);
	core.model = {
		...core.model,
		glossary: [
			entry('Short', [text('short')]),
			entry('Long', [text('first'), text('second')]),
			entry('Table', [table]),
		],
	};
	return editor;
}
function select(view: EditorView, content: string, whole = false) {
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (at < 0 && node.isText && node.text!.includes(content))
			at = pos + node.text!.indexOf(content);
	});
	const { doc } = view.state;
	view.dispatch(
		view.state.tr.setSelection(
			whole
				? TextSelection.create(doc, at, at + content.length)
				: TextSelection.create(doc, at + 1),
		),
	);
}
async function act(editor: DocxEditorElement, action: RibbonAction) {
	const view = viewOf(editor);
	const before = view.state.doc;
	internals(editor).core.inserts.handle(action);
	await vi.waitFor(() => {
		if (view.state.doc === before) throw new Error('waiting');
	});
}
async function pick(editor: DocxEditorElement, name: string) {
	internals(editor).core.inserts.handle({ type: 'controlGallery' });
	const option = await vi.waitFor(() => {
		const found = Array.from(
			editor.shadowRoot!.querySelectorAll<HTMLElement>('.ribbon-list [role="option"]'),
		).find((each) => each.textContent === name);
		if (!found) throw new Error('waiting');
		return found;
	});
	option.click();
}
/** The text the bookmark is around, its paragraphs apart by `|`. */
const markedText = (editor: DocxEditorElement) => {
	const { doc } = viewOf(editor).state;
	const range = bookmarkRanges(doc).find(({ name }) => name === 'mark');
	return range && doc.textBetween(range.from, range.to, '|', '*');
};
async function savedXml(editor: DocxEditorElement) {
	const bytes = await readBytes(await editor.save());
	await loadDocx(bytes);
	const zip = await JSZip.loadAsync(bytes);
	return zip.file('word/document.xml')!.async('string');
}

describe('ranges around what a control command replaces', () => {
	for (const [name, body, expected] of [
		['Short', p(marked(gallery)), 'short'],
		['Long', p(marked(gallery)), 'first|second'],
		['Table', p(marked(gallery)), 'cell|'],
	] as const)
		it(`keeps a bookmark around a gallery control that takes ${name}, and undoes it`, async () => {
			const editor = await open(body + p(run('After')));
			const view = viewOf(editor);
			select(view, 'Pick');
			await pick(editor, name);
			expect(markedText(editor)).toBe(expected);
			const xml = await savedXml(editor);
			expect(xml.match(/<w:bookmarkStart /g)).toHaveLength(1);
			expect(xml.match(/<w:bookmarkEnd /g)).toHaveLength(1);
			undo(view.state, view.dispatch);
			expect(markedText(editor)).toBe('Pick');
		});

	for (const name of ['Short', 'Long'])
		it(`keeps an editable range and a comment around a gallery control that takes ${name}`, async () => {
			const editor = await open(p(editable(gallery)) + p(run('After')));
			const view = viewOf(editor);
			const { schema } = view.state;
			select(view, 'Pick', true);
			const { from, to } = view.state.selection;
			view.dispatch(view.state.tr.addMark(from, to, schema.marks.comment!.create({ id: '3' })));
			select(view, 'Pick');
			await pick(editor, name);
			const comments: string[] = [];
			view.state.doc.descendants((node) => {
				if (node.marks.some((mark) => mark.type.name === 'comment')) comments.push(node.text!);
			});
			expect(comments).toEqual(name === 'Short' ? ['short'] : ['first', 'second']);
			const xml = await savedXml(editor);
			const ranges: unknown[] = [];
			view.state.doc.forEach((node) => ranges.push(node.attrs.permissions?.[0]?.to));
			expect(ranges).toEqual(name === 'Short' ? [5, undefined] : [5, 6, undefined]);
			// Each paragraph of the building block is saved in the range, and nothing else is.
			expect(savedOpen(xml)).toEqual(comments);
		});

	it('takes a building block where a paragraph has bookmark edges that are none', async () => {
		const editor = await open(p(marked(gallery)) + p(run('After')));
		const view = viewOf(editor);
		view.dispatch(
			view.state.tr.setNodeAttribute(0, 'bookmarkAnchors', [null, { name: 'x' }, 'mark']),
		);
		select(view, 'Pick');
		await pick(editor, 'Long');
		expect(view.state.doc.child(0).textContent).toBe('first');
		expect(view.state.doc.child(0).attrs.bookmarkAnchors).toBeNull();
	});

	it('keeps a bookmark around a list control whose entry is chosen', async () => {
		const items =
			'<w:dropDownList><w:listItem w:displayText="One" w:value="1"/><w:listItem w:displayText="Two" w:value="2"/></w:dropDownList>';
		const editor = await open(p(marked(sdt(9, items, run('One')))));
		const view = viewOf(editor);
		view.dispatch(chooseListItem(view.state, '9', 1)!);
		expect(markedText(editor)).toBe('Two');
	});

	it('keeps a bookmark around a prompt that a new control goes over', async () => {
		for (const value of ['checkbox', 'picture'] as const) {
			const editor = await open(p(marked(sdt(9, '<w:showingPlcHdr/>', run('Prompt')))));
			select(viewOf(editor), 'Prompt');
			await act(editor, { type: 'insertContentControl', value });
			expect(markedText(editor)).toBe(value === 'picture' ? '*' : '☐');
		}
	});

	it('keeps a bookmark around a picture that gets a control', async () => {
		const editor = await open(p(run('x')));
		const view = viewOf(editor);
		const image = view.state.schema.nodes.image!.create({
			partName: 'word/media/a.png',
			relId: '',
		});
		view.dispatch(view.state.tr.insert(2, image));
		const anchors = [
			{ name: 'mark', edge: 'start', offset: 1 },
			{ name: 'mark', edge: 'end', offset: 2 },
		];
		view.dispatch(view.state.tr.setNodeAttribute(0, 'bookmarkAnchors', anchors));
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, 2)));
		await act(editor, { type: 'insertContentControl', value: 'picture' });
		expect(markedText(editor)).toBe('*');
	});

	it('keeps the bookmarks in and around the items of a repeating section', async () => {
		const items = (inside: string) => sdt(1, '<w15:repeatingSection/>', inside);
		const editor = await open(
			items(sdt(2, '<w15:repeatingSectionItem/>', p(marked(run('One')))) + item(3, 'Two')),
		);
		const view = viewOf(editor);
		for (const key of ['after', 'before'] as const) {
			select(view, 'One');
			await act(editor, { type: 'repeatingItem', key });
			expect(markedText(editor)).toBe('One');
		}
		select(view, 'Two');
		await act(editor, { type: 'repeatingItem', key: 'delete' });
		expect(markedText(editor)).toBe('One');
		expect((await savedXml(editor)).match(/<w:bookmarkStart /g)).toHaveLength(1);
	});

	it('keeps the bookmarks in paragraphs that are put in a repeating section', async () => {
		const editor = await open(p(marked(run('One'))) + p(run('Two')));
		select(viewOf(editor), 'One');
		await act(editor, { type: 'insertContentControl', value: 'repeatingSection' });
		expect(markedText(editor)).toBe('One');
		const xml = await savedXml(editor);
		expect(xml).toMatch(/repeatingSectionItem[^]*bookmarkStart[^]*One/);
	});
});

describe('comments and editable ranges around what a control command replaces', () => {
	/** The text with a comment, and the text people may edit, by paragraph. */
	function around(editor: DocxEditorElement) {
		const commented: string[] = [];
		const open: string[] = [];
		viewOf(editor).state.doc.descendants((node) => {
			if (!node.isTextblock) return true;
			let text = '';
			node.forEach((child) => {
				if (commentIdsFromNode(child).includes('3')) text += child.text ?? '*';
			});
			if (text) commented.push(text);
			for (const { from, to } of (node.attrs.permissions ?? []) as { from: number; to: number }[])
				if (to > from) open.push(node.textBetween(from, to, '', '*'));
			return false;
		});
		return { commented, open };
	}
	const insertHere = (value: 'checkbox' | 'picture' | 'repeatingSection') => ({
		type: 'insertContentControl' as const,
		value,
	});
	const prompt = p(editable(sdt(9, '<w:showingPlcHdr/>', run('Prompt'))));
	const row = (cell: string) =>
		`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell}</w:tr></w:tbl>`;
	const galleryAround = (content: string) =>
		sdt(7, '<w:docPartList><w:docPartGallery w:val="Quick Parts"/></w:docPartList>', content);
	const items = sdt(
		1,
		'<w15:repeatingSection/>',
		sdt(2, '<w15:repeatingSectionItem/>', p(editable(run('Pick')))) + item(3, 'Two'),
	);
	const cases: [
		name: string,
		body: string,
		run: (editor: DocxEditorElement) => unknown,
		expected: string[],
		start?: string,
	][] = [
		[
			'a list entry',
			p(
				editable(
					sdt(
						9,
						'<w:dropDownList><w:listItem w:displayText="Two" w:value="2"/></w:dropDownList>',
						run('Pick'),
					),
				),
			),
			(editor) => {
				const view = viewOf(editor);
				view.dispatch(chooseListItem(view.state, '9', 0)!);
			},
			['Two'],
		],
		[
			'a check box over a prompt',
			prompt,
			(e) => act(e, insertHere('checkbox')),
			['\u2610'],
			'Prompt',
		],
		['a picture over a prompt', prompt, (e) => act(e, insertHere('picture')), ['*'], 'Prompt'],
		['an item added', items, (e) => act(e, { type: 'repeatingItem', key: 'after' }), ['Pick']],
		[
			'an item deleted beside it',
			items,
			(e) => {
				select(viewOf(e), 'Two');
				return act(e, { type: 'repeatingItem', key: 'delete' });
			},
			['Pick'],
		],
		[
			'a section',
			p(editable(run('Pick'))),
			(e) => act(e, insertHere('repeatingSection')),
			['Pick'],
		],
		['a table entry', p(editable(gallery)), (e) => pick(e, 'Table'), ['cell']],
		...(['Short', 'Long'] as const).flatMap((entry): typeof cases => {
			const expected = entry === 'Short' ? ['short'] : ['first', 'second'];
			const choose = (e: DocxEditorElement) => pick(e, entry);
			return [
				[`${entry} in a block control`, galleryAround(p(editable(run('Pick')))), choose, expected],
				[
					`${entry} in a cell control`,
					row(galleryAround(`<w:tc><w:tcPr/>${p(editable(run('Pick')))}</w:tc>`)),
					choose,
					expected,
				],
			];
		}),
	];
	it.each(cases)(
		'stay with %s, and undo',
		async (_name, body, command, expected, start = 'Pick') => {
			const editor = await open(body + p(run('After')));
			const view = viewOf(editor);
			select(view, start, true);
			const { from, to } = view.state.selection;
			view.dispatch(
				view.state.tr.addMark(from, to, view.state.schema.marks.comment!.create({ ids: ['3'] })),
			);
			select(view, start);
			expect(around(editor)).toEqual({ commented: [start], open: [start] });
			const before = view.state.doc;
			await command(editor);
			await vi.waitFor(() => expect(view.state.doc).not.toBe(before));
			expect(around(editor)).toEqual({ commented: expected, open: expected });
			const xml = await savedXml(editor);
			expect(savedOpen(xml).join('')).toBe(expected.join(''));
			undo(view.state, view.dispatch);
			expect(around(editor)).toEqual({ commented: [start], open: [start] });
		},
	);

	it('stay with a picture that gets a control', async () => {
		const editor = await open(p(editable(run('xy'))));
		const view = viewOf(editor);
		const { schema } = view.state;
		const image = schema.nodes.image!.create({ partName: 'word/media/a.png', relId: '' });
		view.dispatch(view.state.tr.insert(2, image));
		view.dispatch(view.state.tr.addMark(1, 4, schema.marks.comment!.create({ ids: ['3'] })));
		view.dispatch(view.state.tr.setSelection(NodeSelection.create(view.state.doc, 2)));
		expect(around(editor)).toEqual({ commented: ['x*y'], open: ['x*y'] });
		await act(editor, insertHere('picture'));
		expect(around(editor)).toEqual({ commented: ['x*y'], open: ['x*y'] });
	});
});

describe('undo in a step session', () => {
	async function session(body: string) {
		const pair = [await open(body), await open(body)] as const;
		const doc = modelToDoc(pair[0].documentModel!);
		const authority = new CollaborationAuthority({ sessionId: 'controls', doc });
		pair.forEach((editor, index) =>
			editor.startCollaboration({ sessionId: 'controls', clientId: `${index}` }),
		);
		const meet = () => {
			for (let round = 0; round < 4; round++)
				for (const sender of pair) {
					const pending = sender.getPendingCollaboration();
					if (!pending) continue;
					const result = authority.submit(pending);
					if (result.status === 'rejected') throw new Error(result.reason);
					for (const editor of pair)
						expect(editor.receiveCollaboration(result.batch)).toBe('applied');
				}
		};
		const type = (editor: DocxEditorElement, before: string, added: string) => {
			const view = viewOf(editor);
			select(view, before);
			view.dispatch(view.state.tr.insertText(added));
		};
		const texts = () => {
			meet();
			const read = pair.map((editor) =>
				viewOf(editor).state.doc.textBetween(0, viewOf(editor).state.doc.content.size, '|'),
			);
			expect(read[1]).toBe(read[0]);
			return read[0];
		};
		return { pair, meet, type, texts };
	}

	it('keeps what a co-author typed in paragraphs that were put in a section', async () => {
		const { pair, meet, type, texts } = await session(p(run('One')) + p(run('Two')));
		const [a, b] = pair;
		select(viewOf(a), 'One');
		await act(a, { type: 'insertContentControl', value: 'repeatingSection' });
		meet();
		type(b, 'One', 'xy');
		meet();
		const view = viewOf(a);
		undo(view.state, view.dispatch);
		expect(texts()).toBe('Oxyne|Two');
		expect(viewOf(b).state.doc.firstChild!.attrs.contentControl).toBeNull();
	});

	it('keeps what a co-author typed beside an added item, a gallery entry and a picture', async () => {
		const body =
			sdt(1, '<w15:repeatingSection/>', item(2, 'One')) + p(run('Say ') + gallery) + p(run('End'));
		const { pair, meet, type, texts } = await session(body);
		const [a, b] = pair;
		const view = viewOf(a);
		select(view, 'One');
		await act(a, { type: 'repeatingItem', key: 'after' });
		meet();
		type(b, 'One', 'xy');
		meet();
		undo(view.state, view.dispatch);
		expect(texts()).toBe('Oxyne|Say Pick|End');
		select(view, 'Pick');
		await pick(a, 'Short');
		meet();
		type(b, 'Say', 'zz');
		meet();
		undo(view.state, view.dispatch);
		expect(texts()).toBe('Oxyne|Szzay Pick|End');
		select(view, 'End');
		await act(a, { type: 'insertContentControl', value: 'picture' });
		meet();
		type(b, 'E', 'qq');
		meet();
		undo(view.state, view.dispatch);
		expect(texts()).toBe('Oxyne|Szzay Pick|Eqqnd');
	});

	it('brings a deleted item back beside what a co-author typed meanwhile', async () => {
		const body =
			sdt(1, '<w15:repeatingSection/>', item(2, 'One') + item(3, 'Two') + item(4, 'Three')) +
			p(run('End'));
		const { pair, meet, type, texts } = await session(body);
		const [a, b] = pair;
		const view = viewOf(a);
		select(view, 'Two');
		await act(a, { type: 'repeatingItem', key: 'delete' });
		meet();
		type(b, 'One', 'xy');
		type(b, 'Three', 'zz');
		expect(texts()).toBe('Oxyne|Tzzhree|End');
		undo(view.state, view.dispatch);
		expect(texts()).toBe('Oxyne|Two|Tzzhree|End');
		const ids = (editor: DocxEditorElement) => {
			const found: unknown[] = [];
			viewOf(editor).state.doc.forEach((node) => found.push(node.attrs.contentControl?.id));
			return found;
		};
		expect(ids(a)).toEqual(['2', '3', '4', undefined]);
		expect(ids(b)).toEqual(ids(a));
	});
});
