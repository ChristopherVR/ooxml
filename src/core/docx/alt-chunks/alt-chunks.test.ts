import JSZip from 'jszip';
import { afterEach, describe, expect, it, vi } from 'vitest';
import { withImportedContent } from '../imported-content';
import type { DocumentModel, Paragraph, Table } from '../model';
import { layoutDocumentModel } from '../layout/layout';
import { loadDocx } from '../parse';
import {
	altChunkDocx,
	chunkElement,
	docxPart,
	htmlPart,
	type ChunkPart,
} from '../test-support/alt-chunk-fixture';
import { commentDocx, commentText } from '../test-support/comment-content-fixture';
import { bodyText, p, texts } from '../test-support/compare-docs';

const shown = (model: DocumentModel) => bodyText(withImportedContent(model));
const notices = (model: DocumentModel) =>
	model.warnings.filter((warning) => warning.includes('altChunk'));
const measurer = { widthOf: (text: string) => text.length * 6, lineHeightOf: () => 14 };
const load = async (body: string, parts: ChunkPart[], styles?: string) =>
	loadDocx(await altChunkDocx(body, parts, styles));

afterEach(() => vi.unstubAllGlobals());

describe('altChunk content', () => {
	it('shows HTML in place and leaves the model’s own blocks alone', async () => {
		const { model } = await load(p('one') + chunkElement(1) + p('two'), [
			htmlPart('<html><head><title>t</title></head><body><p>in <b>bold</b></p></body></html>'),
		]);
		expect(bodyText(model)).toEqual(['one', 'two']);
		expect(shown(model)).toEqual(['one', 'in bold', 'two']);
		const [content] = model.importedContent!;
		expect((content!.blocks[0] as Paragraph).runs.at(-1)).toMatchObject({
			text: 'bold',
			bold: true,
		});
		expect(notices(model)).toHaveLength(1);
	});

	it('shows RTF, plain text and a web archive', async () => {
		const archive = [
			'MIME-Version: 1.0',
			'Content-Type: multipart/related; boundary="b"',
			'',
			'--b',
			'Content-Type: text/html; charset="utf-8"',
			'',
			'<p>archived</p>',
			'--b--',
			'',
		].join('\r\n');
		const { model } = await load(
			chunkElement(1) + p('a') + chunkElement(2) + p('b') + chunkElement(3) + p('c'),
			[
				{
					name: 'c1.rtf',
					contentType: 'application/rtf',
					content: String.raw`{\rtf1\ansi {\i slanted} text\par}`,
				},
				{ name: 'c2.txt', contentType: 'text/plain', content: 'first\r\nsecond\r\n' },
				{ name: 'c3.mht', contentType: 'message/rfc822', content: archive },
			],
		);
		expect(shown(model)).toEqual(['slanted text', 'a', 'first', 'second', 'b', 'archived', 'c']);
	});

	it('shows a document and the chunks inside it, to a fixed depth', async () => {
		let inner = await altChunkDocx(p('level 5'), []);
		for (let level = 4; level > 0; level--)
			inner = await altChunkDocx(p(`level ${level}`) + chunkElement(1), [docxPart(inner)]);
		const { model } = await loadDocx(inner);
		expect(shown(model)).toEqual(['level 1', 'level 2', 'level 3', 'level 4']);
	});

	it('shows a chunk inside a table cell', async () => {
		const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${p('before')}${chunkElement(1)}${p('after')}</w:tc></w:tr></w:tbl>`;
		const { model } = await load(cell + p('end'), [htmlPart('<p>inside</p>')]);
		const table = withImportedContent(model).blocks[0] as Table;
		expect(texts(table.rows[0]![0]!.paragraphs)).toEqual(['before', 'inside', 'after']);
	});

	it('keeps the element and its part byte for byte when the document is edited', async () => {
		const html = '<p onclick="x()">kept   as\twritten</p><script>1</script>';
		const { model, save } = await load(p('one') + chunkElement(1) + p('two'), [htmlPart(html)]);
		const [first, ...rest] = model.blocks;
		const edited = {
			...model,
			blocks: [{ ...(first as Paragraph), runs: [{ text: 'ONE' }] }, ...rest],
		};
		const saved = await save(edited);
		const zip = await JSZip.loadAsync(saved);
		expect(await zip.file('word/chunk.html')!.async('string')).toBe(html);
		const xml = await zip.file('word/document.xml')!.async('string');
		expect(xml).toMatch(/ONE.*<w:altChunk r:id="chunk1"\/>.*two/s);
		expect(xml).not.toContain('written');
		expect(shown((await loadDocx(saved)).model)).toEqual(['ONE', 'kept as written', 'two']);
	});

	it('returns the source bytes of an unchanged document', async () => {
		const bytes = await altChunkDocx(p('one') + chunkElement(1), [htmlPart('<p>x</p>')]);
		const { model, save } = await loadDocx(bytes);
		expect(await save(model)).toEqual(bytes);
	});

	it('follows its neighbours when blocks around it are deleted', async () => {
		const { model } = await load(p('a', 'b') + chunkElement(1) + p('c', 'd'), [
			htmlPart('<p>x</p>'),
		]);
		const [a, b, c, d] = model.blocks;
		const without = (...blocks: (typeof a)[]) =>
			shown({ ...model, blocks: blocks as DocumentModel['blocks'] });
		expect(without(a, b, d)).toEqual(['a', 'b', 'x', 'd']);
		expect(without(a, c, d)).toEqual(['a', 'x', 'c', 'd']);
		expect(without(a, d)).toEqual(['a', 'x', 'd']);
		expect(without(a)).toEqual(['a', 'x']);
	});

	it('uses the document’s styles, or the source’s own with matchSrc', async () => {
		const style = (size: number) =>
			`<w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:after="${size * 10}"/></w:pPr></w:pPrDefault></w:docDefaults>` +
			`<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
			`<w:style w:type="paragraph" w:styleId="Big"><w:name w:val="Big"/><w:basedOn w:val="Normal"/><w:rPr><w:sz w:val="${size}"/></w:rPr></w:style>`;
		const styled = '<w:p><w:pPr><w:pStyle w:val="Big"/></w:pPr><w:r><w:t>big</w:t></w:r></w:p>';
		const chunk = await altChunkDocx(styled, [], style(40));
		const both = [docxPart(chunk, 'c1.docx'), docxPart(chunk, 'c2.docx')];
		const { model } = await load(
			chunkElement(1) + p('-') + chunkElement(2, true) + p('-'),
			both,
			style(20),
		);
		const [merged, kept] = model.importedContent!;
		expect((merged!.blocks[0] as Paragraph).style).toBe('Big');
		expect(merged!.paragraphStyles).toEqual({});
		const own = (kept!.blocks[0] as Paragraph).style!;
		expect(own).not.toBe('Big');
		const display = withImportedContent(model);
		expect(display.characterStyles!.styles[own]!.formatting.fontSize).toBe(20);
		const root = display.paragraphStyles!.styles[own]!.basedOn!;
		expect(display.paragraphStyles!.styles[root]!.formatting.spacingAfterTwips).toBe(400);
		expect(model.paragraphStyles!.styles[own]).toBeUndefined();
		// The default style of the document stays the default.
		expect(display.paragraphStyles!.styles[root]!.isDefault).toBeUndefined();
	});

	it('gives each list of a chunk a number of its own', async () => {
		const list = '<ol><li>a</li><li>b</li></ol>';
		const { model } = await load(chunkElement(1) + p('-') + chunkElement(2) + p('-'), [
			htmlPart(list, 'c1.html'),
			htmlPart(list, 'c2.html'),
		]);
		const display = withImportedContent(model);
		const ids = model.importedContent!.map(
			(content) => (content.blocks[0] as Paragraph).numbering!.numId,
		);
		expect(new Set(ids).size).toBe(2);
		for (const id of ids) expect(display.numberingCatalog!.nums[id]).toBeDefined();
		expect(model.numberingCatalog).toBeUndefined();
	});

	it('carries a picture that is in the chunk and never asks the network for one', async () => {
		const fetched = vi.fn(() => Promise.reject(new Error('network')));
		vi.stubGlobal('fetch', fetched);
		const png =
			'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/XqkAAAAASUVORK5CYII=';
		const { model, media } = await load(chunkElement(1) + p('end'), [
			htmlPart(
				`<p>x<img src="data:image/png;base64,${png}"><img src="https://tracker.test/p.png"></p>`,
			),
		]);
		const pictures = (model.importedContent![0]!.blocks[0] as Paragraph).runs.flatMap(
			(run) => run.image ?? [],
		);
		expect(pictures).toHaveLength(1);
		expect(media!.get(pictures[0]!.partName)!.length).toBeGreaterThan(50);
		expect(fetched).not.toHaveBeenCalled();
	});

	it('shows the pictures a web archive names by location, from the archive only', async () => {
		const fetched = vi.fn(() => Promise.reject(new Error('network')));
		vi.stubGlobal('fetch', fetched);
		const png =
			'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/XqkAAAAASUVORK5CYII=';
		const archive = (page: string, picture: string, src: string) =>
			[
				'MIME-Version: 1.0',
				'Content-Type: multipart/related; boundary="b"',
				'',
				'--b',
				...(page ? [`Content-Location: ${page}`] : []),
				'Content-Type: text/html; charset="utf-8"',
				'',
				`<p>x<img width="20" height="10" src="${src}"><img src="https://tracker.test/p.png"></p>`,
				'--b',
				`Content-Location: ${picture}`,
				'Content-Transfer-Encoding: base64',
				'Content-Type: image/png',
				'',
				png,
				'--b--',
				'',
			].join('\r\n');
		for (const [page, picture, src] of [
			['file:///C:/a/page.htm', 'file:///C:/a/page_files/image001.png', 'page_files/image001.png'],
			['', 'page_files/a%20b.png', 'page_files/a b.png'],
			['https://site.test/x/', 'https://site.test/p.png', 'https://site.test/p.png'],
		] as const) {
			const { model } = await load(chunkElement(1) + p('end'), [
				{
					name: 'c1.mht',
					contentType: 'message/rfc822',
					content: archive(page, picture, src),
				},
			]);
			const images = (model.importedContent![0]!.blocks[0] as Paragraph).runs.flatMap(
				(run) => run.image ?? [],
			);
			expect(images).toHaveLength(1);
			expect(images[0]).toMatchObject({ widthPx: 20, heightPx: 10 });
		}
		expect(fetched).not.toHaveBeenCalled();
	});

	it('brings the comments of a chunk in the body, under ids of their own', async () => {
		const inner = await commentDocx(`<w:p>${commentText('Look')}</w:p>`);
		const { model } = await load(chunkElement(1) + p('end'), [docxPart(inner)]);
		expect(model.comments ?? []).toEqual([]);
		const display = withImportedContent(model);
		expect(display.comments).toMatchObject([{ author: 'Ada', text: 'Look' }]);
		const [first] = display.blocks as Paragraph[];
		expect(first!.runs.flatMap((run) => run.commentIds ?? [])).toContain(display.comments![0]!.id);
		expect(display.comments![0]!.id).not.toBe('0');

		const header = await loadDocx(
			await altChunkDocx(p('end'), [docxPart(inner)], undefined, [
				{ kind: 'header', content: chunkElement(1) + p('') },
			]),
		);
		const shownHeader = withImportedContent(header.model);
		expect(shownHeader.comments ?? []).toEqual([]);
		const [own] = shownHeader.sections![0]!.headers!.default!.blocks as Paragraph[];
		expect(own!.runs.some((run) => run.commentIds)).toBe(false);
	});

	it('says which content is not shown', async () => {
		const { model } = await load(
			chunkElement(1) + chunkElement(2) + chunkElement(3) + chunkElement(4) + p('end'),
			[
				{ ...htmlPart('', 'c1.html'), external: 'https://chunk.test/a.html' },
				{ name: 'c2.xyz', contentType: 'application/x-unknown', content: 'x' },
				{ name: 'c3.docx', contentType: 'application/zip', content: 'PK broken' },
				{ name: 'c4.txt', contentType: 'text/plain', content: 'x'.repeat(8 * 1024 * 1024 + 1) },
			],
		);
		expect(model.importedContent).toBeUndefined();
		expect(shown(model)).toEqual(['end']);
		const text = notices(model).join('\n');
		expect(notices(model)).toHaveLength(4);
		for (const reason of ['never fetched', 'format', 'damaged', 'larger'])
			expect(text).toContain(reason);
	});

	it('is laid out where it stands', async () => {
		const { model } = await load(p('one') + chunkElement(1) + p('two'), [htmlPart('<p>mid</p>')]);
		const { pages } = layoutDocumentModel(model, measurer);
		const ids = pages.flatMap((page) =>
			page.columns.flatMap((column) => column.blocks.map((block) => block.blockId)),
		);
		expect(ids).toEqual(['p0', model.importedContent![0]!.blocks[0]!.id, 'p1']);
	});

	const box = (content: string) =>
		`<w:p><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="1828800" cy="914400"/><wp:docPr id="7" name="Text Box 7"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1828800" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r></w:p>`;
	const note = (kind: string, id: number, content: string) =>
		`<w:${kind} w:id="${id}">${content}</w:${kind}>`;
	const reference = (id: number) =>
		`<w:p><w:r><w:t>text</w:t></w:r><w:r><w:footnoteReference w:id="${id}"/></w:r></w:p>`;

	it('shows content in headers, footers and notes', async () => {
		const bytes = await altChunkDocx(reference(2) + p('end'), [htmlPart('<p>in</p>')], undefined, [
			{ kind: 'header', content: p('top') + chunkElement(1) + p('') },
			{ kind: 'footer', content: chunkElement(1) },
			{ kind: 'footnotes', content: note('footnote', 2, p('note') + chunkElement(1)) },
		]);
		const { model, save } = await loadDocx(bytes);
		expect(await save(model)).toEqual(bytes);
		const display = withImportedContent(model);
		const [section] = display.sections!;
		expect(texts(section!.headers!.default!.blocks as Paragraph[])).toEqual(['top', 'in', '']);
		expect(texts(section!.footers!.default!.blocks as Paragraph[])).toContain('in');
		expect(texts(display.footnotes!.find(({ id }) => id === '2')!.blocks as Paragraph[])).toEqual([
			'note',
			'in',
		]);
		// None of it is put into the body, and the model itself is as it was.
		expect(shown(model)).toEqual(bodyText(model));
		expect(texts(model.sections![0]!.headers!.default!.blocks as Paragraph[])).toEqual(['top', '']);
	});

	it.each(['', '<w:sdt><w:sdtContent>'])(
		'keeps the chunk of a header and a note that held nothing else when text is typed there (%s)',
		async (open) => {
			const chunk = `${open}${chunkElement(1)}${open && '</w:sdtContent></w:sdt>'}`;
			const { model, save } = await loadDocx(
				await altChunkDocx(reference(2) + p('end'), [htmlPart('<p>in</p>')], undefined, [
					{ kind: 'header', content: chunk },
					{ kind: 'footnotes', content: note('footnote', 2, chunk) },
				]),
			);
			const typed = (text: string): Paragraph[] => [
				{ type: 'paragraph', id: `new-${text}`, runs: [{ text }] },
			];
			const header = model.sections![0]!.headers!.default!;
			expect(header.blocks).toEqual([]);
			header.blocks = typed('head');
			model.footnotes!.find(({ id }) => id === '2')!.blocks = typed('foot');
			const stories = (own: DocumentModel) => {
				const display = withImportedContent(own);
				return [
					texts(display.sections![0]!.headers!.default!.blocks as Paragraph[]),
					texts(display.footnotes!.find(({ id }) => id === '2')!.blocks as Paragraph[]),
				];
			};
			const expected = [
				['in', 'head'],
				['in', 'foot'],
			];
			expect(stories(model)).toEqual(expected);
			const saved = await save(model);
			const zip = await JSZip.loadAsync(saved);
			for (const part of ['word/header1.xml', 'word/footnotes2.xml']) {
				expect(await zip.file(part)!.async('string')).toMatch(
					/<w:altChunk r:id="chunk1"\/>.*<w:p[ >]/s,
				);
				expect(
					await zip.file(part.replace('word/', 'word/_rels/') + '.rels')!.async('string'),
				).toContain('Id="chunk1"');
			}
			expect(await zip.file('word/chunk.html')!.async('string')).toBe('<p>in</p>');
			expect(stories((await loadDocx(saved)).model)).toEqual(expected);
		},
	);

	it('keeps the place of a chunk in a header whose paragraphs were replaced', async () => {
		const { model, save } = await loadDocx(
			await altChunkDocx(p('end'), [htmlPart('<p>in</p>')], undefined, [
				{ kind: 'header', content: p('a') + chunkElement(1) + p('b') + chunkElement(1) },
			]),
		);
		const header = model.sections![0]!.headers!.default!;
		const read = header.blocks as Paragraph[];
		const typed = (text: string): Paragraph => ({
			type: 'paragraph',
			id: `new-${text}`,
			runs: [{ text }],
		});
		const headerOf = (own: DocumentModel) =>
			texts(withImportedContent(own).sections![0]!.headers!.default!.blocks as Paragraph[]);
		for (const [blocks, expected] of [
			[
				[typed('c'), typed('d')],
				['c', 'in', 'd', 'in'],
			],
			[[typed('c')], ['c', 'in', 'in']],
			[
				[typed('c'), typed('d'), typed('e')],
				['c', 'd', 'e', 'in', 'in'],
			],
			[
				[typed('c'), typed('d'), read[1]!],
				['c', 'd', 'in', 'b', 'in'],
			],
		] as const) {
			header.blocks = [...blocks];
			expect(headerOf(model)).toEqual(expected);
			expect(headerOf((await loadDocx(await save(model))).model)).toEqual(expected);
		}
	});

	it('shows a package whose parts are UTF-16', async () => {
		const zip = await JSZip.loadAsync(await altChunkDocx(p('wide'), []));
		const xml = await zip.file('word/document.xml')!.async('string');
		const wide = `\ufeff${xml}`;
		zip.file(
			'word/document.xml',
			Uint8Array.from({ length: wide.length * 2 }, (_, index) => {
				const code = wide.charCodeAt(index >> 1);
				return index % 2 ? code >> 8 : code & 0xff;
			}),
		);
		const { model } = await load(chunkElement(1) + p('end'), [
			docxPart(await zip.generateAsync({ type: 'uint8array' })),
		]);
		expect(shown(model)).toEqual(['wide', 'end']);
	});

	it('shows content in a text box', async () => {
		const { model } = await load(box(p('a') + chunkElement(1) + p('b')) + p('end'), [
			htmlPart('<p>in</p>'),
		]);
		const inBox = (shownModel: DocumentModel) =>
			texts(
				(shownModel.blocks[0] as Paragraph).runs.find((run) => run.image)!.image!.textBoxContent!
					.blocks as Paragraph[],
			);
		expect(inBox(model)).toEqual(['a', 'b']);
		expect(inBox(withImportedContent(model))).toEqual(['a', 'in', 'b']);
	});

	it('brings the notes of a chunk in the body, and none into a header', async () => {
		const inner = await altChunkDocx(reference(2), [], undefined, [
			{ kind: 'footnotes', content: note('footnote', 2, p('inner note')) },
		]);
		const { model } = await loadDocx(
			await altChunkDocx(reference(2) + chunkElement(1) + p('end'), [docxPart(inner)], undefined, [
				{ kind: 'footnotes', content: note('footnote', 2, p('own note')) },
				{ kind: 'header', content: chunkElement(1) + p('') },
			]),
		);
		const display = withImportedContent(model);
		const references = display.blocks.flatMap((block) =>
			block.type === 'paragraph' ? block.runs.flatMap((run) => run.noteReference?.id ?? []) : [],
		);
		expect(new Set(references).size).toBe(2);
		expect(
			references.map((id) =>
				texts(display.footnotes!.find((own) => own.id === id)!.blocks as Paragraph[]).join(),
			),
		).toEqual(['own note', 'inner note']);
		const [first] = display.sections![0]!.headers!.default!.blocks as Paragraph[];
		expect(first!.runs.some((run) => run.noteReference)).toBe(false);
	});

	it('applies the style sheet that is in the HTML and fetches no other', async () => {
		const fetched = vi.fn(() => Promise.reject(new Error('network')));
		vi.stubGlobal('fetch', fetched);
		const { model } = await load(chunkElement(1) + p('end'), [
			htmlPart(
				'<html><head><link rel="stylesheet" href="https://tracker.test/a.css"><style>@import url(https://tracker.test/b.css); p.note { text-align: center; color: #ff0000 } .big { font-size: 20pt; font-family: Georgia, serif }</style></head><body><p class="note">a <span class="big" style="color:#00ff00">b</span></p></body></html>',
			),
		]);
		const [paragraph] = model.importedContent![0]!.blocks as Paragraph[];
		expect(paragraph!.align).toBe('center');
		const [first] = paragraph!.runs;
		expect(first!.color?.toLowerCase()).toContain('ff0000');
		expect(paragraph!.runs.at(-1)).toMatchObject({
			text: 'b',
			fontSize: 20,
			fontFamily: 'Georgia',
		});
		expect(paragraph!.runs.at(-1)!.color?.toLowerCase()).toContain('00ff00');
		expect(fetched).not.toHaveBeenCalled();
	});

	it('shows the pictures of an RTF and says when one is left out', async () => {
		const png =
			'89504e470d0a1a0a0000000d49484452000000010000000108060000001f15c4890000000a49444154789c6360000000020001e221bc330000000049454e44ae426082';
		const rtf = (content: string): ChunkPart => ({
			name: 'c.rtf',
			contentType: 'application/rtf',
			content: `{\\rtf1\\ansi a${content}\\par}`,
		});
		const { model, media } = await load(chunkElement(1) + p('end'), [
			rtf(`{\\pict\\pngblip\\picwgoal300\\pichgoal300 ${png}}`),
		]);
		const image = (model.importedContent![0]!.blocks[0] as Paragraph).runs.find(
			(run) => run.image,
		)!.image!;
		expect(image.widthPx).toBe(20);
		expect(media!.get(image.partName)!.length).toBe(png.length / 2);
		expect(notices(model)).toHaveLength(1);
		const other = await load(chunkElement(1) + p('end'), [rtf('{\\pict\\dibitmap0 00}')]);
		expect(notices(other.model).join()).toContain('are not shown');
	});

	it('says when the end of long HTML lost its formatting', async () => {
		const spans = '<b>x</b>'.repeat(70_000);
		const { model } = await load(chunkElement(1) + p('end'), [htmlPart(`<p>${spans}</p>`)]);
		expect(notices(model).join()).toContain('plain text');
	});
});
