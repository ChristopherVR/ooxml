import { describe, expect, it } from 'vitest';
import { createDocument, loadDocx, saveDocx } from '../docx/index';
import { expectParagraph } from '../docx/test-support/access';
import { readEmbeddableOfficePackage } from '../opc/index';
import { createEditSession, loadXlsx, saveXlsx } from '../xlsx/index';
import { captionLines } from './icon';
import {
	createOfficeObject,
	embeddedInDocument,
	OFFICE_OBJECT_KINDS,
	officeObjectAfterEdit,
	officeObjectFormat,
	officeObjectIcon,
	officeObjectPicture,
} from './index';

/** Every address in a picture that is not the name of an XML namespace. */
const addresses = (svg: string) =>
	[...svg.matchAll(/(?:https?:|\/\/)[^"]*/g)]
		.map(String)
		.filter((address) => !/www\.w3\.org\/(?:2000\/svg|1999\/xlink)$/.test(address));

describe('a new object', () => {
	it.each(OFFICE_OBJECT_KINDS)('is a package its container admits as %s', async (kind) => {
		const bytes = await createOfficeObject(kind);
		await expect(readEmbeddableOfficePackage(bytes, kind)).resolves.toEqual(
			officeObjectFormat(kind),
		);
	});

	it('has the ProgID that Office gives a new object of its kind', () => {
		expect(OFFICE_OBJECT_KINDS.map((kind) => officeObjectFormat(kind).progId)).toEqual([
			'Excel.Sheet.12',
			'PowerPoint.Show.12',
			'Word.Document.12',
			'Visio.Drawing.15',
		]);
	});

	it('shows its content at the size Office gives it, with no address in it', async () => {
		const sizes: Record<string, unknown> = {};
		for (const kind of OFFICE_OBJECT_KINDS) {
			const picture = await officeObjectPicture(await createOfficeObject(kind), kind);
			sizes[kind] = picture && [picture.widthPx, picture.heightPx];
			expect(addresses(picture?.svg ?? '')).toEqual([]);
		}
		// The renderer of a drawing needs a browser: `ooxml-ui/office-object` draws it.
		expect(sizes).toEqual({ xlsx: [448, 200], pptx: [640, 360], docx: [624, 19], vsdx: undefined });
	});
});

describe('the picture of an object', () => {
	it('shows the text of a document as text, not as markup', async () => {
		const model = createDocument();
		expectParagraph(model.blocks[0]).runs = [{ text: 'Hello & <b>' }];
		const picture = await officeObjectPicture(await saveDocx(model), 'docx');
		expect(picture?.svg).toContain('>Hello</text>');
		expect(picture?.svg).toContain('>&amp;</text>');
		expect(picture?.svg).toContain('>&lt;b&gt;</text>');
	});

	it('grows with the cells of a workbook that showed all of them', async () => {
		const before = await createOfficeObject('xlsx');
		const workbook = await loadXlsx(before);
		expect(workbook.oleSize).toBe('A1:G10');
		const session = createEditSession(workbook);
		session.setCellInput(0, 0, 0, 'Hello & <b>');
		session.setCellInput(0, 11, 8, '42');
		const stored = await officeObjectAfterEdit(before, await saveXlsx(workbook), 'xlsx');
		expect((await loadXlsx(stored)).oleSize).toBe('A1:I12');
		const picture = await officeObjectPicture(stored, 'xlsx');
		expect([picture?.widthPx, picture?.heightPx]).toEqual([576, 240]);
		expect(picture?.svg).toContain('>Hello &amp; &lt;b&gt;</text>');
		expect(picture?.svg).toContain('>42</text>');
	});

	it('keeps showing a part of a sheet that was chosen', async () => {
		const workbook = await loadXlsx(await createOfficeObject('xlsx'));
		workbook.oleSize = 'A1:B2';
		const session = createEditSession(workbook);
		session.setCellInput(0, 5, 5, 'x');
		const before = await saveXlsx(workbook);
		session.setCellInput(0, 20, 9, 'y');
		const after = await saveXlsx(workbook);
		await expect(officeObjectAfterEdit(before, after, 'xlsx')).resolves.toBe(after);
		expect((await loadXlsx(after)).oleSize).toBe('A1:B2');
	});
});

describe('an object shown as an icon', () => {
	it('has its caption below, at the size Office uses', () => {
		const { svg, widthPx, heightPx } = officeObjectIcon('docx', 'A & <b>');
		expect([widthPx, heightPx]).toEqual([100, 65]);
		expect(svg).toContain('>A &amp; &lt;b&gt;</text>');
		expect(addresses(svg)).toEqual([]);
		// A character that XML has no form for would make the whole picture unreadable.
		expect(officeObjectIcon('docx', 'A\u0001B').svg).toContain('>AB</text>');
	});

	it('breaks a long caption and shortens one that needs more than three lines', () => {
		expect(captionLines('Word Document')).toEqual(['Word Document']);
		expect(captionLines('Averyveryverylongsingleword.docx')).toEqual([
			'Averyveryverylon',
			'gsingleword.docx',
		]);
		expect(
			captionLines('A quarterly budget with a name that is far too long for an icon.xlsx'),
		).toEqual(['A quarterly', 'budget with a', 'name that is fa\u2026']);
	});
});

it('reads only embedded files of the document it is given', async () => {
	const { model } = await loadDocx(await saveDocx(createDocument()));
	await expect(embeddedInDocument(model, 'word/document.xml')).rejects.toThrow('unsupported path');
	await expect(embeddedInDocument(model, 'word/embeddings/none.docx')).rejects.toThrow(
		'no longer exists',
	);
	await expect(
		embeddedInDocument(createDocument(), 'word/embeddings/none.docx'),
	).resolves.toBeUndefined();
});
