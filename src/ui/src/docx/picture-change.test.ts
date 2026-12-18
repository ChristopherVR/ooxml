// @vitest-environment jsdom
import { afterAll, afterEach, beforeAll, describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type Paragraph } from 'ooxml-core/docx';
import { encodePng } from 'ooxml-core/drawingml';
import { closeHistory, undo } from 'prosemirror-history';
import { rejectAllChanges } from './review-commands';
import { NodeSelection, TextSelection } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { DocxEditorElement, registerDocxEditor } from './index';
import { at, paragraphAt } from './test-support';

registerDocxEditor();
beforeAll(() => {
	Object.defineProperty(document, 'execCommand', { configurable: true, value: () => false });
});
// The next file in this worker shares the document.
afterAll(() => void Reflect.deleteProperty(document, 'execCommand'));
afterEach(() => document.body.replaceChildren());

const NS = [
	'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"',
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
	'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
	'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
].join(' ');
const png = (width: number, height: number) =>
	encodePng(width, height, new Uint8Array(width * height * 3).fill(120));
const drawing = (id: number, alt: string) =>
	`<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent cx="952500" cy="476250"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:docPr id="${id}" name="Picture ${id}" descr="${alt}"/><wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="476250"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

/** Two pictures that share one media part, as Word writes a copied picture. */
async function sharedDocx(settings = ''): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p>${drawing(1, 'First')}${drawing(2, 'Second')}</w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>',
	);
	zip.file('word/media/image1.png', png(8, 4));
	zip.file(
		'word/settings.xml',
		`<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">${settings}</w:settings>`,
	);
	zip.file(
		'[Content_Types].xml',
		'<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="png" ContentType="image/png"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
	);
	return zip.generateAsync({ type: 'uint8array' });
}

async function open(settings?: string) {
	const editor = document.createElement('docx-editor') as DocxEditorElement;
	document.body.append(editor);
	await editor.load(await sharedDocx(settings));
	const view = (editor as unknown as { view: EditorView }).view;
	const positions: number[] = [];
	view.state.doc.descendants((node, pos) => {
		if (node.type.name === 'image') positions.push(pos);
	});
	const select = (index: number) =>
		view.dispatch(
			view.state.tr.setSelection(NodeSelection.create(view.state.doc, positions[index]!)),
		);
	const images = () =>
		(paragraphAt(editor.documentModel!.blocks, 0) as Paragraph).runs.map((run) => run.image!);
	const errors: string[] = [];
	editor.addEventListener('document-error', (event) =>
		errors.push(String((event as CustomEvent).detail?.message ?? (event as CustomEvent).detail)),
	);
	const root = editor.shadowRoot!;
	const input = root.querySelector<HTMLInputElement>('.dve-picture-change-input')!;
	/** Chooses `bytes` in the file chooser behind Change Picture > From a File. */
	const choose = async (bytes: Uint8Array, name = 'new.png', type = 'image/png') => {
		Object.defineProperty(input, 'files', {
			configurable: true,
			value: [new File([bytes.slice()], name, { type })],
		});
		await import('./picture-change');
		input.dispatchEvent(new Event('change'));
		await new Promise((resolve) => setTimeout(resolve, 20));
	};
	return { editor, view, select, images, errors, root, choose };
}
const zipOf = async (editor: DocxEditorElement) => JSZip.loadAsync(await editor.saveBytes());

describe('Picture Format > Change Picture', () => {
	it('offers From a File and From Clipboard on the Adjust group', async () => {
		const { root, select } = await open();
		select(0);
		const menu = root.querySelector<HTMLSelectElement>('select[aria-label="Change Picture"]')!;
		expect([...menu.options].map((option) => option.value)).toEqual(['file', 'clipboard']);
		expect(menu.disabled).toBe(false);
	});

	it('changes one picture of a shared part, keeps the rest, saves and reloads', async () => {
		const { editor, view, select, images, choose, errors } = await open();
		select(0);
		await choose(png(30, 10));
		expect(errors).toEqual([]);
		const [first, second] = images();
		expect(first!.partName).toMatch(/^word\/media\/dve-picture-/);
		expect(second!.partName).toBe('word/media/image1.png');
		expect(first).toMatchObject({ altText: 'First', widthPx: 100 });
		// A 3:1 picture fits the 2:1 frame by width.
		expect(first!.heightPx / first!.widthPx).toBeCloseTo(1 / 3, 1);
		const saved = await zipOf(editor);
		const rels = await saved.file('word/_rels/document.xml.rels')!.async('string');
		expect(rels.match(/relationships\/image"/g)).toHaveLength(2);
		expect(saved.file('word/media/image1.png')).not.toBeNull();
		const media = Object.keys(saved.files).filter((name) => /^word\/media\/.+\.png$/.test(name));
		expect(media).toHaveLength(2);
		const content = await saved.file('[Content_Types].xml')!.async('string');
		expect(content).toContain('Extension="png"');
		const reloaded = await loadDocx(await editor.saveBytes());
		const runs = (at(reloaded.model.blocks, 0) as Paragraph).runs;
		expect(runs.map((run) => run.image?.altText)).toEqual(['First', 'Second']);
		expect(new Set(runs.map((run) => run.image?.partName)).size).toBe(2);
		// One undo step brings the old image back.
		undo(view.state, view.dispatch);
		expect(images()[0]!.partName).toBe('word/media/image1.png');
	});

	it('drops the old part once the last picture using it changed', async () => {
		const { editor, select, choose } = await open();
		select(0);
		await choose(png(8, 4));
		select(1);
		await choose(png(8, 4), 'two.png');
		const saved = await zipOf(editor);
		expect(saved.file('word/media/image1.png')).toBeNull();
		const rels = await saved.file('word/_rels/document.xml.rels')!.async('string');
		expect(rels).not.toContain('image1.png');
	});

	it('works with track changes on: a deletion and an insertion that accept and reject', async () => {
		const { editor, view, select, images, choose, errors } = await open('<w:trackRevisions/>');
		expect(editor.documentModel!.trackChanges).toBe(true);
		select(0);
		await choose(png(8, 4));
		expect(errors).toEqual([]);
		const runs = () => (paragraphAt(editor.documentModel!.blocks, 0) as Paragraph).runs;
		expect(runs().map((run) => run.revision?.kind)).toEqual(['delete', 'insert', undefined]);
		expect(images().map((image) => image.partName === 'word/media/image1.png')).toEqual([
			true,
			false,
			true,
		]);
		// The new picture is the one selected.
		expect(view.state.selection).toBeInstanceOf(NodeSelection);
		expect((view.state.selection as NodeSelection).node.attrs.partName).toBe(images()[1]!.partName);
		// The tracked change survives a save and reload.
		const reloaded = await loadDocx(await editor.saveBytes());
		expect(
			(at(reloaded.model.blocks, 0) as Paragraph).runs.map((run) => run.revision?.kind),
		).toEqual(['delete', 'insert', undefined]);
		view.dispatch(closeHistory(view.state.tr));
		expect(rejectAllChanges(view)).toBe(true);
		expect(images().map((image) => image.partName)).toEqual([
			'word/media/image1.png',
			'word/media/image1.png',
		]);
	});

	it('refuses a file that is not a picture, whatever its name or type', async () => {
		const { select, images, choose, errors } = await open();
		select(0);
		await choose(new TextEncoder().encode('<svg onload="x"/>'), 'fake.png', 'image/png');
		expect(images()[0]!.partName).toBe('word/media/image1.png');
		expect(errors).toHaveLength(1);
	});

	it('does nothing when the selection moved while the file was read', async () => {
		const { view, select, images, choose } = await open();
		select(0);
		const pending = choose(png(8, 4));
		view.dispatch(view.state.tr.setSelection(TextSelection.create(view.state.doc, 1)));
		await pending;
		expect(images()[0]!.partName).toBe('word/media/image1.png');
	});

	it('is refused in a read-only editor', async () => {
		const { editor, select, images, choose } = await open();
		select(0);
		editor.readOnly = true;
		await choose(png(8, 4));
		expect(images()[0]!.partName).toBe('word/media/image1.png');
	});

	it('does nothing when the editor was removed during the read', async () => {
		const { editor, select, images, choose, view } = await open();
		select(0);
		const pending = choose(png(8, 4));
		editor.remove();
		await pending;
		expect(view.isDestroyed || images()[0]!.partName === 'word/media/image1.png').toBe(true);
	});
});
