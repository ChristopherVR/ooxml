import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { Block, Paragraph } from '../model';
import { loadDocx } from '../parse';
import { saveDocx } from '../save';
import { detectDocumentFormat, loadDocument } from './detect';

const encoder = new TextEncoder();
const PNG =
	'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/XqkAAAAASUVORK5CYII=';
const pngBytes = Uint8Array.from(atob(PNG), (char) => char.charCodeAt(0));
const pngHex = Array.from(pngBytes, (byte) => byte.toString(16).padStart(2, '0')).join('');
const text = (paragraph: Block | undefined) =>
	paragraph?.type === 'paragraph' ? paragraph.runs.map((run) => run.text).join('') : undefined;

describe('RTF import', () => {
	it('does not emit native Word math settings as document text', async () => {
		const bytes = encoder.encode(
			String.raw`{\rtf1\ansi{\mmathPr\mmathFont34\mbrkBin0\mdispDef1}Body\par}`,
		);
		const { model } = await loadDocument(bytes);
		expect(model.blocks.map(text)).toEqual(['Body']);
	});

	it('imports RTF footnotes and endnotes as DOCX note stories', async () => {
		const rtf = String.raw`{\rtf1\ansi Body{\super\chftn}{\footnote\pard\plain\chftn Footnote text}{\super\chftn}{\footnote\ftnalt\pard\plain\chftn Endnote text}\par}`;
		const { model } = await loadDocument(encoder.encode(rtf));
		expect((model.blocks[0] as Paragraph).runs.flatMap((run) => run.noteReference ?? [])).toEqual([
			{ kind: 'footnote', id: '1' },
			{ kind: 'endnote', id: '1' },
		]);
		expect(text(model.footnotes?.[0]?.blocks[0])).toBe('Footnote text');
		expect(text(model.endnotes?.[0]?.blocks[0])).toBe('Endnote text');
	});

	it('preserves scoped formatting, code page text, Unicode and named styles across DOCX edits', async () => {
		const rtf = String.raw`{\rtf1\ansi\ansicpg1252\deff0
{\fonttbl{\f0\froman Times New Roman;}{\f1\fswiss Arial;}}
{\colortbl;\red255\green0\blue0;}
{\stylesheet{\s0 Normal;}{\s1\sbasedon0\qc\f0\fs32 Heading;}{\*\cs2\i Emphasis;}}
\pard\s1 Heading\par
\pard\f1\fs24 Caf\'e9 \uc1\u8364? \u-10179?\u-8704? {\b\cf1 bold} {\cs2 italic} plain\par}`;
		const bytes = encoder.encode(rtf);
		expect(detectDocumentFormat(bytes)).toBe('rtf');
		const loaded = await loadDocument(bytes);
		const [heading, body] = loaded.model.blocks as Paragraph[];
		expect(loaded.model.characterStyles?.docDefaults.fontFamily).toBe('Times New Roman');
		expect(loaded.model.paragraphStyles?.styles[heading!.style!]).toMatchObject({
			name: 'Heading',
			formatting: { align: 'center' },
		});
		expect(text(body)).toBe('Café € 😀 bold italic plain');
		expect(body!.runs).toEqual(
			expect.arrayContaining([
				expect.objectContaining({
					text: 'bold',
					bold: true,
					color: '#ff0000',
					fontFamily: 'Arial',
					fontSize: 12,
				}),
				expect.objectContaining({ text: 'italic', style: expect.any(String) }),
				expect.objectContaining({ text: ' plain', fontFamily: 'Arial', fontSize: 12 }),
			]),
		);
		expect(body!.runs.at(-1)?.bold).toBeUndefined();
		body!.runs.push({ text: '!' });
		const saved = await loaded.saveDocx!();
		expect(detectDocumentFormat(saved)).toBe('docx');
		expect(text((await loadDocx(saved)).model.blocks[1])).toContain('plain!');
	});

	it('converts page settings, headers, cached fields, lists, rows and pictures', async () => {
		const rtf = String.raw`{\rtf1\ansi\paperw10000\paperh14000\margl1500
{\*\listtable{\list{\listlevel\levelnfc0\levelstartat1{\leveltext\'02\'00.;}}\listid4}}
{\*\listoverridetable{\listoverride\listid4\listoverridecount0\ls2}}
{\header Header {\field{\*\fldinst PAGE}{\fldrslt 1}}\par}
\pard\ls2\ilvl0 Item\par
\pard\trowd\cellx2000\cellx4000\intbl A\cell B\cell\row
\pard{\pict\pngblip\picwgoal300\pichgoal150 ${pngHex}}\par
\sect\sectd\pgwsxn9000 Second section\par}`;
		const loaded = await loadDocument(encoder.encode(rtf));
		expect(loaded.model.sections).toHaveLength(2);
		expect(loaded.model.sections?.[0]).toMatchObject({
			pageWidthTwips: 10000,
			marginLeftTwips: 1500,
		});
		expect(loaded.model.sections?.[1]?.pageWidthTwips).toBe(9000);
		const header = loaded.model.sections?.[0]?.headers?.default?.blocks[0] as Paragraph;
		// A local field becomes a live complex Word field keeping its cached result.
		expect(
			header?.runs.map(({ text, fieldChar, fieldCode, field }) => ({
				text,
				fieldChar,
				fieldCode,
				field,
			})),
		).toEqual([
			{ text: 'Header ' },
			{ text: '', fieldChar: 'begin' },
			{ text: '', fieldCode: 'PAGE' },
			{ text: '', fieldChar: 'separate' },
			{ text: '1', field: { instr: 'PAGE' } },
			{ text: '', fieldChar: 'end' },
		]);
		expect(loaded.model.blocks[0]).toMatchObject({ numbering: { numId: 1, level: 0 } });
		expect(loaded.model.numberingCatalog?.abstractNums['1']?.levels[0]?.lvlText).toBe('%1.');
		const table = loaded.model.blocks[1];
		expect(
			table?.type === 'table' && table.rows[0]?.map((cell) => text(cell.paragraphs[0])),
		).toEqual(['A', 'B']);
		const pic = (loaded.model.blocks[2] as Paragraph).runs[0]?.image;
		expect(pic).toMatchObject({ widthPx: 20, heightPx: 10, contentType: 'image/png' });
		expect(loaded.media?.get(pic!.partName)).toEqual(pngBytes);
	});

	it('rejects malformed RTF and honors the configured input size cap', async () => {
		await expect(loadDocument(encoder.encode(String.raw`{\rtf1\ansi text`))).rejects.toThrow(
			'Unterminated RTF',
		);
		await expect(
			loadDocument(encoder.encode(String.raw`{\rtf1 abc}`), { limits: { maxInputBytes: 5 } }),
		).rejects.toThrow('RTF exceeds');
	});
});

const namespaces = `xmlns:o="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
	xmlns:t="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
	xmlns:s="urn:oasis:names:tc:opendocument:xmlns:style:1.0"
	xmlns:f="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"
	xmlns:d="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
	xmlns:v="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
	xmlns:b="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
	xmlns:x="http://www.w3.org/1999/xlink"`;

function odt(body: string, template = false): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file('mimetype', `application/vnd.oasis.opendocument.text${template ? '-template' : ''}`, {
		compression: 'STORE',
	});
	zip.file(
		'content.xml',
		`<o:document-content ${namespaces}>
		<o:automatic-styles>
			<s:style s:name="Bold" s:family="text"><s:text-properties f:font-weight="bold"/></s:style>
			<t:list-style s:name="Numbered"><t:list-level-style-number t:level="1" s:num-format="1" s:num-suffix="."/></t:list-style>
		</o:automatic-styles>
		<o:body><o:text>${body}</o:text></o:body>
	</o:document-content>`,
	);
	zip.file(
		'styles.xml',
		`<o:document-styles ${namespaces}>
		<o:font-face-decls><s:font-face s:name="Times" v:font-family="'Times New Roman'"/></o:font-face-decls>
		<o:styles>
			<s:default-style s:family="paragraph"><s:text-properties s:font-name="Times" f:font-size="12pt"/></s:default-style>
			<s:style s:name="Centered" s:family="paragraph"><s:paragraph-properties f:text-align="center"/></s:style>
		</o:styles>
		<o:automatic-styles><s:page-layout s:name="A4"><s:page-layout-properties f:page-width="21cm" f:page-height="29.7cm" f:margin="2cm"/></s:page-layout></o:automatic-styles>
		<o:master-styles><s:master-page s:name="Standard" s:page-layout-name="A4"><s:header><t:p>Header</t:p></s:header></s:master-page></o:master-styles>
	</o:document-styles>`,
	);
	zip.file('Pictures/image.png', pngBytes);
	return zip.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
}

describe('OpenDocument Text import', () => {
	it('keeps a nested table in cell order and positions an anchored picture', async () => {
		const bytes =
			await odt(`<b:table><b:table-row><b:table-cell b:number-columns-spanned="2"><t:p>Before</t:p>
			<b:table><b:table-row><b:table-cell><t:p>Nested</t:p></b:table-cell></b:table-row></b:table>
			<t:p>After</t:p></b:table-cell><b:covered-table-cell/></b:table-row>
			<b:table-row><b:table-cell><t:p>A</t:p></b:table-cell><b:table-cell><t:p>B</t:p></b:table-cell></b:table-row></b:table>
			<t:p><d:frame t:anchor-type="paragraph" v:x="0.5in" v:y="1in" v:width="1in" v:height="1in"><d:image x:href="Pictures/image.png"/></d:frame></t:p>`);
		const loaded = await loadDocument(bytes);
		const saved = await loadDocx(await loaded.saveDocx!());
		const [table, paragraph] = saved.model.blocks;
		expect(table).toMatchObject({
			type: 'table',
			rows: [
				[
					{
						gridSpan: 2,
						sourceBlocks: [
							{ type: 'paragraph', runs: [{ text: 'Before' }] },
							{ type: 'table', rows: [[{ paragraphs: [{ runs: [{ text: 'Nested' }] }] }]] },
							{ type: 'paragraph', runs: [{ text: 'After' }] },
						],
					},
				],
				[expect.anything(), expect.anything()],
			],
		});
		expect((paragraph as Paragraph).runs[0]?.image).toMatchObject({
			anchored: true,
			placement: { offsetXPx: 48, offsetYPx: 96, relativeFromV: 'paragraph' },
		});
	});

	it('writes the trailing cell paragraph required by Word after a nested table', async () => {
		const bytes = await odt(`<b:table><b:table-row><b:table-cell><t:p>Outer</t:p>
			<b:table><b:table-row><b:table-cell><t:p>Inner</t:p></b:table-cell></b:table-row></b:table>
			</b:table-cell></b:table-row></b:table>`);
		const { model } = await loadDocument(bytes);
		const table = model.blocks[0];
		expect(
			table?.type === 'table' && table.rows[0]?.[0]?.sourceBlocks?.map((block) => block.type),
		).toEqual(['paragraph', 'table', 'paragraph']);
	});

	it('preserves note stories, comment anchors, vertical merges and list restarts', async () => {
		const bytes =
			await odt(`<t:p><o:annotation o:name="a"><t:p>Review this</t:p></o:annotation>AB<o:annotation-end o:name="a"/>
			<t:note t:note-class="endnote"><t:note-body><t:p>Endnote body</t:p></t:note-body></t:note></t:p>
			<t:list t:style-name="Numbered"><t:list-item t:start-value="7"><t:p>Restarted</t:p></t:list-item></t:list>
			<b:table><b:table-row><b:table-cell b:number-rows-spanned="2"><t:p>Merge</t:p></b:table-cell><b:table-cell><t:p>A</t:p></b:table-cell></b:table-row>
			<b:table-row><b:covered-table-cell/><b:table-cell><t:p>B</t:p></b:table-cell></b:table-row></b:table>`);
		const { model } = await loadDocument(bytes);
		const [paragraph, item, table] = model.blocks;
		expect(model.comments?.[0]).toMatchObject({ text: 'Review this' });
		expect((paragraph as Paragraph).runs).toEqual(
			expect.arrayContaining([
				expect.objectContaining({ text: 'AB', commentIds: ['0'] }),
				expect.objectContaining({ noteReference: { kind: 'endnote', id: '1' } }),
			]),
		);
		expect(text(model.endnotes?.[0]?.blocks[0])).toBe('Endnote body');
		const numId = (item as Paragraph).numbering?.numId;
		expect(model.numberingCatalog?.nums[String(numId)]?.levelOverrides?.[0]?.startOverride).toBe(7);
		expect(table?.type === 'table' && table.rows.map((row) => row[0]?.verticalMerge)).toEqual([
			'restart',
			'continue',
		]);
	});

	it.each([false, true])(
		'detects packaged text (template: %s) and round-trips the imported Word model',
		async (template) => {
			const bytes = await odt(
				`<t:h t:outline-level="1" t:style-name="Centered">Heading</t:h>
			<t:p>Body <t:span t:style-name="Bold">bold</t:span><t:s t:c="2"/>tail</t:p>
			<t:list t:style-name="Numbered"><t:list-item><t:p>Item</t:p></t:list-item></t:list>
			<b:table><b:table-row><b:table-cell b:number-columns-repeated="2"><t:p>Cell</t:p></b:table-cell></b:table-row></b:table>
			<t:p><d:frame v:width="1in" v:height="0.5in"><d:image x:href="Pictures/image.png"/></d:frame></t:p>`,
				template,
			);
			const larger = new Uint8Array(bytes.length + 5);
			larger.set(bytes, 5);
			const view = larger.subarray(5);
			expect(detectDocumentFormat(view)).toBe('odt');
			const loaded = await loadDocument(view);
			const { model } = loaded;
			expect(model.characterStyles?.docDefaults).toMatchObject({
				fontFamily: 'Times New Roman',
				fontSize: 12,
			});
			const [heading, paragraph, item, table, picture] = model.blocks;
			expect(
				model.paragraphStyles?.styles[(heading as Paragraph).style!]?.formatting.outlineLevel,
			).toBe(1);
			expect(text(paragraph)).toBe('Body bold  tail');
			expect((paragraph as Paragraph).runs).toContainEqual(
				expect.objectContaining({ text: 'bold', bold: true }),
			);
			expect(item).toMatchObject({ numbering: { numId: 1, level: 0 } });
			expect(model.numberingCatalog?.abstractNums['1']?.levels[0]?.numFmt).toBe('decimal');
			expect(
				table?.type === 'table' && table.rows[0]?.map((cell) => text(cell.paragraphs[0])),
			).toEqual(['Cell', 'Cell']);
			expect(model.sections?.[0]?.pageWidthTwips).toBe(11906);
			expect(text(model.sections?.[0]?.headers?.default?.blocks[0])).toBe('Header');
			const image = (picture as Paragraph).runs[0]?.image;
			expect(image).toMatchObject({ widthPx: 96, heightPx: 48 });
			expect(loaded.media?.get(image!.partName)).toEqual(pngBytes);
			(paragraph as Paragraph).runs.push({ text: '!' });
			const reopened = await loadDocx(await saveDocx(model));
			expect(text(reopened.model.blocks[1])).toBe('Body bold  tail!');
			expect(reopened.media?.size).toBe(1);
		},
	);

	it('uses ODF-specific diagnostics and applies part and repeat limits', async () => {
		const bytes = await odt('<t:p>Text</t:p>');
		await expect(loadDocument(bytes, { limits: { maxDocumentPartBytes: 10 } })).rejects.toThrow(
			'OpenDocument Text part content.xml exceeds',
		);
		const repeated = await odt(
			'<b:table><b:table-row b:number-rows-repeated="10000000"/></b:table>',
		);
		await expect(loadDocument(repeated)).rejects.toThrow('too many converted elements');
	});
});
