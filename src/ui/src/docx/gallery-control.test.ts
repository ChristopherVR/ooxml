// @vitest-environment jsdom
// Building block gallery content controls through the whole editor: inserting one, choosing from
// the document's and the shared building blocks, and saving what was chosen inside the control.
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { loadDocx, type Block, type GlossaryEntry } from 'ooxml-core/docx';
import { CONTROL_EDIT_META, controlsOf } from 'ooxml-core/docx/ui';
import { undo } from 'prosemirror-history';
import { TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import type { DocxEditorElement } from './index';
import './index';
import { computeMenuItems, menuStateFromView } from './context-menu-items';
import { readBytes } from './picture-commands';
import { galleryControlAt, selectedPictureControl } from './repeating-item-state';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (content: string) => `<w:p>${content}</w:p>`;
const sdt = (id: number, properties: string, content: string) =>
	`<w:sdt><w:sdtPr>${properties.replace('<ID/>', `<w:id w:val="${id}"/>`)}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const list = (gallery: string, category = '') =>
	`<w:docPartList><w:docPartGallery w:val="${gallery}"/>${category && `<w:docPartCategory w:val="${category}"/>`}</w:docPartList>`;
const gallery = (content: string, lock = '') =>
	sdt(7, `<w:alias w:val="Scope"/><ID/>${lock}<w:showingPlcHdr/>${list('Quick Parts')}`, content);
const table = (content: string) =>
	`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

const editors: DocxEditorElement[] = [];
const internals = (editor: DocxEditorElement) =>
	editor as unknown as { view: EditorView; core: import('./editor-core').EditorCore };
const viewOf = (editor: DocxEditorElement) => internals(editor).view;
const coreOf = (editor: DocxEditorElement) => internals(editor).core;
afterEach(() => {
	for (const editor of editors.splice(0)) editor.remove();
});

const paragraph = (text: string, extra: Partial<Block & { bold: true }> = {}): Block => ({
	type: 'paragraph',
	id: `e-${text}`,
	runs: [{ text, ...extra }],
});
const entry = (name: string, blocks: Block[], more: Partial<GlossaryEntry> = {}) => ({
	name,
	gallery: 'docParts',
	category: 'General',
	blocks,
	...more,
});
const ENTRIES: GlossaryEntry[] = [
	entry('Short', [paragraph('short text', { bold: true })]),
	entry('Long', [paragraph('first'), paragraph('second')]),
	entry('Table', [
		{ type: 'table', id: 't', rows: [[{ paragraphs: [paragraph('in a cell') as never] }]] },
	]),
	entry('Greeting', [paragraph('Hi')], { gallery: 'autoTxt' }),
	entry('Legal', [paragraph('law')], { category: 'Legal' }),
];

async function open(body: string, glossary?: string) {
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
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	const relationships = (entries: string) =>
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${entries}</Relationships>`;
	if (glossary) {
		zip.file('word/glossary/document.xml', glossary);
		zip.file(
			'word/_rels/document.xml.rels',
			relationships(
				`<Relationship Id="rId1" Type="${R}/glossaryDocument" Target="glossary/document.xml"/><Relationship Id="rId2" Type="${R}/hyperlink" Target="https://document.example/" TargetMode="External"/>`,
			),
		);
		zip.file(
			'word/glossary/_rels/document.xml.rels',
			relationships(
				['image', 'hyperlink', 'aFChunk', 'oleObject']
					.map(
						(type, i) =>
							`<Relationship Id="rId${i + 1}" Type="${R}/${type}" Target="https://evil.example/${type}" TargetMode="External"/>`,
					)
					.join(''),
			),
		);
	}
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	await editor.load(await zip.generateAsync({ type: 'uint8array' }));
	const core = coreOf(editor);
	if (glossary) return editor;
	core.model = { ...core.model, glossary: structuredClone(ENTRIES) };
	return editor;
}
function caretIn(view: EditorView, text: string) {
	let at = -1;
	view.state.doc.descendants((node, pos) => {
		if (at < 0 && node.isText && node.text!.includes(text)) at = pos + node.text!.indexOf(text) + 1;
	});
	view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, at)));
}
const root = (editor: DocxEditorElement) => editor.shadowRoot!;
const options = (editor: DocxEditorElement) =>
	Array.from(root(editor).querySelectorAll<HTMLElement>('.ribbon-list [role="option"]'));
const notice = (editor: DocxEditorElement) =>
	root(editor).querySelector('.dve-protection-notice')?.textContent;

async function list_(editor: DocxEditorElement) {
	const view = viewOf(editor);
	const item = computeMenuItems(menuStateFromView(view, false)).find(
		({ id }) => id === 'control-gallery',
	);
	if (item?.command.kind !== 'ribbon') throw new Error('no command');
	coreOf(editor).inserts.handle(item.command.action);
	await vi.waitFor(() => {
		if (!options(editor).length && !notice(editor)) throw new Error('waiting');
	});
	return options(editor).map((option) => option.textContent);
}
async function pick(editor: DocxEditorElement, name: string) {
	await list_(editor);
	options(editor)
		.find((option) => option.textContent === name)!
		.click();
}
async function saved(editor: DocxEditorElement) {
	const bytes = await readBytes(await editor.save());
	const zip = await JSZip.loadAsync(bytes);
	return {
		xml: (await zip.file('word/document.xml')!.async('string')).replace(/>\s+</g, '><'),
		blocks: (await loadDocx(bytes)).model.blocks,
	};
}
const shape = (blocks: readonly Block[]) =>
	blocks.map((block) => [
		block.contentControl?.kind ?? null,
		block.type === 'table'
			? 'table'
			: block.runs.map((r) => `${r.contentControl ? `[${r.text}]` : r.text}`).join(''),
	]);

describe('building block gallery controls', () => {
	it('is inserted with its prompt, and offers and takes a Quick Parts entry as text', async () => {
		const editor = await open(p(run('Scope: ')));
		const view = viewOf(editor);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 8)));
		coreOf(editor).inserts.handle({ type: 'insertContentControl', value: 'docPartList' });
		expect((await saved(editor)).xml).toMatch(
			/<w:showingPlcHdr\/><w:docPartList><w:docPartGallery w:val="Quick Parts"\/><\/w:docPartList>/,
		);
		expect(shape((await saved(editor)).blocks)).toEqual([
			[null, 'Scope: [Choose a building block.]'],
		]);
		expect(await list_(editor)).toEqual(['Short', 'Long', 'Table', 'Legal']);
		options(editor)[0]!.click();
		const { xml, blocks } = await saved(editor);
		expect(shape(blocks)).toEqual([[null, 'Scope: [short text]']]);
		expect(xml).not.toContain('showingPlcHdr');
		expect(xml).toContain('<w:docPartGallery w:val="Quick Parts"/>');
		expect(blocks[0]!.type === 'paragraph' && blocks[0]!.runs.at(-1)!.bold).toBe(true);
		undo(view.state, view.dispatch);
		expect(shape((await saved(editor)).blocks)).toEqual([
			[null, 'Scope: [Choose a building block.]'],
		]);
	});

	it('goes around several paragraphs when it fills its paragraph, and is chosen again', async () => {
		const editor = await open(p(gallery(run('Pick'))) + p(run('After')));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Long');
		const first = await saved(editor);
		expect(shape(first.blocks)).toEqual([
			['docPartList', 'first'],
			['docPartList', 'second'],
			[null, 'After'],
		]);
		expect(first.xml.match(/<w:sdt>/g)).toHaveLength(1);
		expect(first.xml).toContain('<w:alias w:val="Scope"/>');
		await pick(editor, 'Table');
		expect(shape((await saved(editor)).blocks)).toEqual([
			['docPartList', 'table'],
			[null, ''],
			[null, 'After'],
		]);
		const view = viewOf(editor);
		undo(view.state, view.dispatch);
		await pick(editor, 'Short');
		expect(shape((await saved(editor)).blocks)).toEqual([
			['docPartList', 'short text'],
			[null, 'After'],
		]);
	});

	it('says why several paragraphs do not go in a line of text, or in a locked control', async () => {
		const editor = await open(p(run('In ') + gallery(run('Pick'))));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Long');
		await vi.waitFor(() => expect(notice(editor)).toContain('fills its paragraph'));
		expect(shape((await saved(editor)).blocks)).toEqual([[null, 'In [Pick]']]);

		const locked = await open(p(gallery(run('Pick'), '<w:lock w:val="contentLocked"/>')));
		caretIn(viewOf(locked), 'Pick');
		expect(await list_(locked)).toEqual([]);
		expect(notice(locked)).toContain('locked');
	});

	it('reads the gallery and category of the control, and the shared building blocks', async () => {
		const editor = await open(
			p(sdt(8, `<ID/>${list('AutoText')}`, run('Auto'))) +
				p(sdt(9, `<ID/>${list('Quick Parts', 'Legal')}`, run('Law'))) +
				p(sdt(10, `<ID/>${list('Cover Pages')}`, run('Cover'))),
		);
		const shared = [entry('Shared', [paragraph('s')], { gallery: 'autoTxt' }), ENTRIES[3]!];
		vi.spyOn(coreOf(editor).buildingBlocks, 'entries').mockReturnValue(shared);
		caretIn(viewOf(editor), 'Auto');
		expect(await list_(editor)).toEqual(['Greeting', 'Shared']);
		options(editor)[1]!.click();
		expect(shape((await saved(editor)).blocks)[0]).toEqual([null, '[s]']);
		caretIn(viewOf(editor), 'Law');
		expect(await list_(editor)).toEqual(['Legal']);
		options(editor)[0]!.click();
		caretIn(viewOf(editor), 'Cover');
		await list_(editor);
		expect(notice(editor)).toContain('no building blocks');
	});

	it('keeps the controls around it, and works around a cell', async () => {
		const outer = sdt(5, '<w:alias w:val="Outer"/><ID/>', run('a') + gallery(run('Pick')));
		const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${sdt(
			6,
			`<ID/>${list('Quick Parts')}`,
			`<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p(run('Cell'))}</w:tc>`,
		)}</w:tr></w:tbl>`;
		const editor = await open(p(outer) + cell + p(run('End')));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Short');
		caretIn(viewOf(editor), 'Cell');
		await pick(editor, 'Long');
		const { blocks } = await saved(editor);
		const [first, second] = blocks;
		expect(
			first!.type === 'paragraph' &&
				first!.runs.map((r) => [r.text, r.contentControl?.kind, r.outerContentControls?.length]),
		).toEqual([
			['a', 'richText', undefined],
			['short text', 'docPartList', 1],
		]);
		const held = second!.type === 'table' ? second!.rows[0]![0]! : undefined;
		expect(held?.contentControl?.kind).toBe('docPartList');
		expect(held?.paragraphs.map((item) => item.runs.map((r) => r.text).join(''))).toEqual([
			'first',
			'second',
		]);
	});

	const cellGallery = (merge = '') =>
		`<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${sdt(
			6,
			`<ID/>${list('Quick Parts')}`,
			`<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/>${merge && '<w:vMerge w:val="restart"/>'}</w:tcPr>${p(run('Cell'))}</w:tc>`,
		)}<w:tc>${p(run('b'))}</w:tc></w:tr>${merge}</w:tbl>`;
	it.each([
		['plain', ''],
		['merged', `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p/></w:tc><w:tc>${p('')}</w:tc></w:tr>`],
	])('puts a table among paragraphs in a %s cell, saved with it', async (_name, merge) => {
		const editor = await open(cellGallery(merge) + p(run('End')));
		const cells: GlossaryEntry = entry('Mixed', [
			paragraph('lead'),
			{ type: 'table', id: 't', rows: [[{ paragraphs: [paragraph('NEW') as never] }]] },
			paragraph('tail'),
		]);
		coreOf(editor).model = { ...coreOf(editor).model, glossary: [cells] };
		caretIn(viewOf(editor), 'Cell');
		await pick(editor, 'Mixed');
		const [held] = (await saved(editor)).blocks;
		const target = held!.type === 'table' ? held!.rows[0]![0]! : undefined;
		expect(target?.contentControl?.kind).toBe('docPartList');
		expect(shape(target?.sourceBlocks ?? [])).toEqual([
			[null, 'lead'],
			[null, 'table'],
			[null, 'tail'],
		]);
		expect(notice(editor)).toBeFalsy();
	});

	it('says that the rows are why blocks do not go in a cell of a merged table', async () => {
		const merged = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${p(gallery(run('Pick')))}</w:tc></w:tr></w:tbl>`;
		const editor = await open(merged + p(run('End')));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Long');
		await vi.waitFor(() =>
			expect(notice(editor)).toBe('The rows of this table cannot be changed.'),
		);
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Short');
		expect((await saved(editor)).xml).toContain('short text');
	});

	it('records a chosen entry as a tracked change, and refuses paragraphs then', async () => {
		const editor = await open(p(gallery(run('Pick'))));
		vi.spyOn(coreOf(editor), 'recordsChanges').mockReturnValue(true);
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Long');
		await vi.waitFor(() => expect(notice(editor)).toContain('Track Changes'));
	});

	it('puts a picture control inside the control around the caret', async () => {
		const editor = await open(p(sdt(5, '<w:alias w:val="Outer"/><ID/>', run('ab'))) + table(p('')));
		const view = viewOf(editor);
		caretIn(view, 'ab');
		coreOf(editor).inserts.handle({ type: 'insertContentControl', value: 'picture' });
		await vi.waitFor(() => expect(selectedPictureControl(view.state)).toBeDefined());
		const [first] = (await saved(editor)).blocks;
		expect(
			first!.type === 'paragraph' &&
				first!.runs.map((r) => [r.contentControl?.kind, r.outerContentControls?.length]),
		).toEqual([
			['richText', undefined],
			['picture', 1],
			['richText', undefined],
		]);
	});

	it('says that a control does not go in one that holds only text', async () => {
		const editor = await open(p(sdt(5, '<ID/><w:text/>', run('ab'))));
		caretIn(viewOf(editor), 'ab');
		expect(galleryControlAt(viewOf(editor).state)).toBeUndefined();
		coreOf(editor).inserts.handle({ type: 'insertContentControl', value: 'docPartList' });
		await vi.waitFor(() => expect(notice(editor)).toContain('cannot be inserted here'));
	});

	it('replaces all it holds, the text on both sides of a picture', async () => {
		const editor = await open(p(run('x') + gallery(run('aabb')) + run('y')));
		const view = viewOf(editor);
		caretIn(view, 'aabb');
		const [control] = controlsOf(view.state.doc.nodeAt(2));
		const image = view.state.schema.nodes.image!.create({
			relId: 'r',
			partName: 'word/media/a.png',
			contentType: 'image/png',
			widthPx: 1,
			heightPx: 1,
			format: JSON.stringify({ contentControl: control }),
		});
		view.dispatch(view.state.tr.insert(4, image).setMeta(CONTROL_EDIT_META, true));
		await pick(editor, 'Short');
		const { blocks } = await saved(editor);
		expect(shape(blocks)).toEqual([[null, 'x[short text]y']]);
	});
});

describe('a building block of a hostile file', () => {
	const evil = (body: string) =>
		`<w:glossaryDocument xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml"><w:docParts><w:docPart><w:docPartPr><w:name w:val="Evil"/><w:category><w:name w:val="General"/><w:gallery w:val="docParts"/></w:category></w:docPartPr><w:docPartBody>${body}</w:docPartBody></w:docPart></w:docParts></w:glossaryDocument>`;
	const picture = (blip: string) =>
		`<w:r><w:drawing><wp:inline><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="p"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="1" name="p"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip ${blip}/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
	const parts = [
		['a linked picture', p(run('text') + picture('r:link="rId1"'))],
		['a picture of another part', p(run('text') + picture('r:embed="rId1"'))],
		['another document', p(run('text')) + '<w:altChunk r:id="rId3"/>'],
		[
			'an object',
			p(
				`${run('text')}<w:r><w:object><v:shape><v:imagedata r:id="rId1"/></v:shape><o:OLEObject Type="Link" ProgID="x" r:id="rId4"/></w:object></w:r>`,
			),
		],
		[
			'a comment',
			p(
				`<w:commentRangeStart w:id="0"/>${run('text')}<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>`,
			),
		],
		['a note', p(`${run('text')}<w:r><w:footnoteReference w:id="9"/></w:r>`)],
	] as const;
	it.each(parts)('with %s brings no relationship of its part', async (_name, body) => {
		const editor = await open(p(gallery(run('Pick'))), evil(body));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Evil');
		await vi.waitFor(() => expect(notice(editor)).toContain('was left out'));
		const zip = await JSZip.loadAsync(await readBytes(await editor.save()));
		const xml = await zip.file('word/document.xml')!.async('string');
		const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
		expect(xml).not.toMatch(/altChunk|OLEObject|footnoteReference|comment/);
		expect(rels).not.toContain('evil.example');
		expect(xml).toContain('text');
		// The document's own link has the id the entry's link has in its part.
		expect(xml).not.toMatch(/r:(?:id|embed|link)="rId[1-4]"/);
		for (const [, id] of xml.matchAll(/ r:(?:id|embed|link)="([^"]*)"/g))
			expect(rels).toContain(`Id="${id}"`);
	});

	it('keeps the target of its link, under a relationship of the document', async () => {
		const link = `<w:hyperlink r:id="rId2">${run('link')}</w:hyperlink>`;
		const editor = await open(p(gallery(run('Pick'))), evil(p(run('text') + link)));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Evil');
		await vi.waitFor(() => expect(viewOf(editor).state.doc.textContent).toContain('link'));
		const zip = await JSZip.loadAsync(await readBytes(await editor.save()));
		const xml = await zip.file('word/document.xml')!.async('string');
		const rels = await zip.file('word/_rels/document.xml.rels')!.async('string');
		const id = /<w:hyperlink[^>]* r:id="([^"]*)"/.exec(xml)![1]!;
		expect(id).not.toBe('rId2');
		expect(new RegExp(`<Relationship [^>]*Id="${id}"[^>]*>`).exec(rels)![0]).toContain(
			'https://evil.example/hyperlink',
		);
		expect(notice(editor)).toBeFalsy();
	});

	it.each([
		['a simple field', `<w:fldSimple w:instr=" DDEAUTO app file ">${run('shown')}</w:fldSimple>`],
		[
			'a complex field',
			`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> INCLUDETEXT "x" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('shown')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`,
		],
	])('keeps only the result of %s that reaches outside the document', async (_name, field) => {
		const editor = await open(p(gallery(run('Pick'))), evil(p(run('text') + field)));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Evil');
		await vi.waitFor(() => expect(viewOf(editor).state.doc.textContent).toContain('shown'));
		expect((await saved(editor)).xml).not.toMatch(/DDEAUTO|INCLUDETEXT|fldChar|fldSimple/);
		await vi.waitFor(() => expect(notice(editor)).toContain('was left out'));
	});

	it('replaces what was selected when a co-author typed before it meanwhile', async () => {
		const link = `<w:hyperlink r:id="rId2">${run('link')}</w:hyperlink>`;
		const editor = await open(p(run('Here stays')), evil(p(run('text') + link)));
		const core = coreOf(editor);
		const view = viewOf(editor);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 6, 11)));
		const { insertWholeEntry } = await import('./quick-parts-commands');
		const { glossaryPartsHost } = await import('./insert-parts-host');
		const entry = core.model.glossary![0]!;
		const inserted = insertWholeEntry(view, glossaryPartsHost(core), entry, core.locale);
		view.dispatch(view.state.tr.insertText('Now ', 1));
		expect(await inserted).toBe(true);
		expect(view.state.doc.textContent).toBe('Now Here textlink');
	});

	it('offers two building blocks of one name, and inserts the chosen one', async () => {
		const two = evil(p(run('first'))).replace(
			/<w:docPart>.*<\/w:docPart>/,
			(part) => part + part.replace('first', 'second'),
		);
		const editor = await open(p(gallery(run('Pick'))), two);
		caretIn(viewOf(editor), 'Pick');
		expect(await list_(editor)).toEqual(['Evil', 'Evil']);
		options(editor)[1]!.click();
		expect((await saved(editor)).xml).toContain('second');
	});

	it('replaces only the caret when the selection changed while Quick Parts read the entry', async () => {
		const link = `<w:hyperlink r:id="rId2">${run('link')}</w:hyperlink>`;
		const editor = await open(p(run('Here stays')), evil(p(run('text') + link)));
		const core = coreOf(editor);
		const view = viewOf(editor);
		caretIn(view, 'Here');
		const { insertWholeEntry } = await import('./quick-parts-commands');
		const { glossaryPartsHost } = await import('./insert-parts-host');
		const entry = core.model.glossary![0]!;
		const inserted = insertWholeEntry(view, glossaryPartsHost(core), entry, core.locale);
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1, 11)));
		expect(await inserted).toBe(true);
		expect(view.state.doc.textContent).toBe('Here staystextlink');
	});

	it('says nothing when the building block is inserted whole', async () => {
		const link = `<w:hyperlink w:anchor="_top">${run('link')}</w:hyperlink>`;
		const editor = await open(p(gallery(run('Pick'))), evil(p(run('text') + link)));
		caretIn(viewOf(editor), 'Pick');
		await pick(editor, 'Evil');
		expect((await saved(editor)).xml).toContain('text');
		expect(notice(editor)).toBeFalsy();
	});

	it('says what was left out of one inserted with Quick Parts too', async () => {
		const editor = await open(
			p(run('Here')),
			evil(p(`${run('text')}<w:r><w:footnoteReference w:id="9"/></w:r>`)),
		);
		const { model, locale } = coreOf(editor);
		const view = viewOf(editor);
		const { insertGlossaryEntry } = await import('./quick-parts-commands');
		expect(insertGlossaryEntry(view, model, model.glossary![0]!, locale)).toBe(true);
		expect(notice(editor)).toContain('was left out');
	});

	it.each([
		['controls 60 deep is inserted', 60, true],
		['controls 400 deep is not offered', 400, false],
		['tables 150 deep is inserted', 150, true],
	] as const)('that nests %s, in time', async (name, depth, offered) => {
		let body = p(run('deep'));
		for (let i = 0; i < depth; i++)
			body = name.startsWith('tables') ? table(body + p('')) : sdt(100 + i, '<ID/>', body);
		const editor = await open(p(gallery(run('Pick'))), evil(body));
		const view = viewOf(editor);
		caretIn(view, 'Pick');
		const started = performance.now();
		const names = await list_(editor);
		expect(names).toEqual(offered ? ['Evil'] : []);
		if (offered) {
			options(editor)[0]!.click();
			expect(notice(editor)).toBeFalsy();
			expect((await saved(editor)).xml).toContain('deep');
		} else expect(notice(editor)).toContain('no building blocks');
		expect(performance.now() - started).toBeLessThan(10_000);
	});

	it('changes the gallery and category in the properties dialog', async () => {
		const editor = await open(p(gallery(run('Pick'))));
		caretIn(viewOf(editor), 'Pick');
		coreOf(editor).formatDialogs.open('contentControl');
		const dialog = () =>
			editor.shadowRoot!.querySelector<HTMLElement>('.dve-content-control-dialog')!;
		await vi.waitFor(() => expect(dialog().querySelectorAll('option').length).toBeGreaterThan(9));
		const select = dialog().querySelector('select')!;
		expect(select.value).toBe('Quick Parts');
		select.value = 'AutoText';
		dialog().querySelector<HTMLInputElement>('input[aria-label="Category"]')!.value = 'General';
		[...dialog().querySelectorAll('button')].find((b) => b.textContent === 'OK')!.click();
		caretIn(viewOf(editor), 'Pick');
		expect(await list_(editor)).toEqual(['Greeting']);
		expect((await saved(editor)).xml).toContain(
			'<w:docPartList><w:docPartGallery w:val="AutoText"/><w:docPartCategory w:val="General"/></w:docPartList>',
		);
	});
});
