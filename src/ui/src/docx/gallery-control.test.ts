// @vitest-environment jsdom
// Building block gallery content controls through the whole editor: inserting one, choosing from
// the document's and the shared building blocks, and saving what was chosen inside the control.
import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { loadDocx, type Block, type GlossaryEntry } from 'ooxml-core/docx';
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
		`<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
	);
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	editors.push(editor);
	await editor.load(await zip.generateAsync({ type: 'uint8array' }));
	const core = coreOf(editor);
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
});
