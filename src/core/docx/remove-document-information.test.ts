import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './parse';
import { WORD_NS } from './xml';
import {
	inspectDocument,
	INSPECTION_CATEGORIES,
	type InspectionCategory,
} from './inspect-document';
import { scrubPersonalXml } from './personal-information';
import { collapsedHeadingIds, expandCollapsedHeadings } from './collapsed-headings';
import { allowPersonalInformation, removeDocumentInformation } from './remove-document-information';
import { readFile } from 'node:fs/promises';
import { createDocument, type Paragraph } from './model';
import { AUTHOR, inspectFixture, REVIEWER, xmlParts } from './test-support/inspect-fixture';

/** Loads the fixture, removes `categories`, saves (as the editor does) and reloads. */
async function removeAndSave(categories: readonly InspectionCategory[]) {
	const loaded = await loadDocx(await inspectFixture());
	const next = removeDocumentInformation(loaded.model, categories);
	const bytes = await loaded.save(next, undefined, {
		modified: { at: new Date('2026-02-01T00:00:00Z'), author: REVIEWER },
	});
	const reloaded = await loadDocx(bytes);
	return { next, parts: await xmlParts(bytes), reloaded: reloaded.model };
}

const findings = (model: Parameters<typeof inspectDocument>[0], category: InspectionCategory) =>
	inspectDocument(model, [category])[0]!.findings;

describe('removeDocumentInformation', () => {
	it('removes comments with their parts and accepts every tracked change', async () => {
		const { parts, reloaded } = await removeAndSave(['comments']);
		expect(findings(reloaded, 'comments')).toEqual([]);
		const document = parts.get('word/document.xml')!;
		expect(document).not.toMatch(/commentRange|commentReference|<w:ins\b/);
		expect(document).toContain('Tracked insertion.');
		// Word deletes the emptied comment parts too, with their relationships and content types.
		expect([...parts.keys()].filter((name) => /comments/i.test(name))).toEqual([]);
		expect(parts.get('word/_rels/document.xml.rels')).not.toMatch(/comments/i);
		expect(parts.get('[Content_Types].xml')).not.toMatch(/comments/i);
		// Who took part in the review is another category.
		expect(parts.has('word/people.xml')).toBe(true);
	});

	it('deletes the pictures only the removed comments used', async () => {
		const zip = await JSZip.loadAsync(await inspectFixture());
		const png = new Uint8Array([0x89, 0x50, 0x4e, 0x47]);
		zip.file('word/media/only.png', png);
		zip.file('word/media/shared.png', png);
		const image = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';
		zip.file(
			'word/_rels/comments.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${image}" Target="media/only.png"/><Relationship Id="rId2" Type="${image}" Target="media/shared.png"/></Relationships>`,
		);
		zip.file(
			'word/_rels/header1.xml.rels',
			`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${image}" Target="media/shared.png"/></Relationships>`,
		);
		zip.file(
			'word/header1.xml',
			(await zip.file('word/header1.xml')!.async('string')).replace(
				'</w:p>',
				'<w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:imagedata xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/></v:shape></w:pict></w:r></w:p>',
			),
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const saved = await JSZip.loadAsync(
			await loaded.save(removeDocumentInformation(loaded.model, ['comments'])),
		);
		expect(saved.file('word/_rels/comments.xml.rels')).toBeNull();
		expect(saved.file('word/media/only.png')).toBeNull();
		expect(saved.file('word/media/shared.png')).not.toBeNull();
	});

	it.each([
		['an open and close pair', (xml: string) => xml.replace(/\/>/g, '></Relationship>')],
		['single quotes', (xml: string) => xml.replace(/"/g, "'")],
		[
			'a prefix',
			(xml: string) =>
				xml.replace(/<(\/?)Relationship/g, '<$1p:Relationship').replace('xmlns=', 'xmlns:p='),
		],
	])('leaves no relationship to a deleted part when they are written with %s', async (_as, as) => {
		const zip = await JSZip.loadAsync(await inspectFixture());
		const rels = 'word/_rels/document.xml.rels';
		zip.file(rels, as(await zip.file(rels)!.async('string')));
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(loaded.model.comments?.length).toBeGreaterThan(0);
		const parts = await xmlParts(
			await loaded.save(removeDocumentInformation(loaded.model, ['comments'])),
		);
		expect(parts.has('word/comments.xml')).toBe(false);
		expect(parts.get(rels)).toContain('header1.xml');
		expect(parts.get(rels)).not.toMatch(/comments/i);
	});

	it('writes the comment parts again for a comment added after the removal', async () => {
		const loaded = await loadDocx(await inspectFixture());
		const bytes = await loaded.save(removeDocumentInformation(loaded.model, ['comments']));
		const again = await loadDocx(bytes);
		const [first, ...blocks] = again.model.blocks;
		const paragraph = first as Paragraph;
		const saved = await again.save({
			...again.model,
			blocks: [
				{ ...paragraph, runs: paragraph.runs.map((run) => ({ ...run, commentIds: ['7'] })) },
				...blocks,
			],
			comments: [{ id: '7', author: REVIEWER, text: 'New' }],
		});
		expect((await loadDocx(saved)).model.comments).toMatchObject([{ id: '7', text: 'New' }]);
		const parts = await xmlParts(saved);
		expect(parts.get('[Content_Types].xml')).toContain('/word/comments.xml');
		expect(parts.get('word/_rels/document.xml.rels')).toMatch(/relationships\/comments"/);
	});

	it('removes properties and personal information as Word does, with no names left', async () => {
		const { parts, reloaded } = await removeAndSave(['properties']);
		expect(findings(reloaded, 'properties')).toEqual([]);
		for (const [name, xml] of parts) {
			expect(xml, name).not.toContain(AUTHOR);
			expect(xml, name).not.toContain(REVIEWER);
			expect(xml, name).not.toMatch(/\sw:date=|dateUtc=/);
		}
		const document = parts.get('word/document.xml')!;
		expect(document).toContain('w:author="Author"');
		expect(parts.get('word/comments.xml')).toMatch(/w:author="Author"[^>]*w:initials="A"/);
		const settings = parts.get('word/settings.xml')!;
		expect(settings).toMatch(
			/<w:zoom[^>]*\/><w:removePersonalInformation\/><w:removeDateAndTime\/>/,
		);
		expect(settings).not.toMatch(/attachedTemplate|w15:docId/);
		expect(parts.has('word/_rels/settings.xml.rels')).toBe(false);
		expect(parts.has('word/people.xml')).toBe(false);
		expect(parts.has('word/commentsExtensible.xml')).toBe(false);
		expect(parts.has('docProps/custom.xml')).toBe(false);
		expect(parts.get('_rels/.rels')).not.toContain('custom.xml');
		const core = parts.get('docProps/core.xml')!;
		expect(core).not.toMatch(/dc:title|cp:keywords|cp:category|dc:creator|cp:lastModifiedBy/);
		// Word keeps the dates and revision number of the package itself.
		expect(core).toMatch(/dcterms:created[^>]*>2026-01-02T03:04:00Z/);
		const app = parts.get('docProps/app.xml')!;
		expect(app).not.toMatch(/Company|Manager/);
		expect(app).toContain('<Template>Normal.dotm</Template>');
		expect(reloaded.packageInformation).toMatchObject({
			removePersonalInformation: true,
			removeDateAndTime: true,
			customXmlParts: ['customXml/item1.xml'],
		});
	});

	it('keeps personal information out of later saves while the setting is on', async () => {
		const loaded = await loadDocx(await inspectFixture());
		const removed = await loaded.save(removeDocumentInformation(loaded.model, ['properties']));
		const again = await loadDocx(removed);
		const later = {
			id: '9',
			author: REVIEWER,
			initials: 'BR',
			date: '2026-03-01T00:00:00Z',
			text: 'Later',
		};
		const bytes = await again.save(
			{ ...again.model, comments: [...(again.model.comments ?? []), later] },
			undefined,
			{ modified: { author: REVIEWER } },
		);
		for (const [name, xml] of await xmlParts(bytes)) {
			expect(xml, name).not.toContain(REVIEWER);
			expect(xml, name).not.toMatch(/\sw:date=|dateUtc=/);
		}
	});

	it('lets personal information be saved again', async () => {
		const loaded = await loadDocx(await inspectFixture());
		expect(allowPersonalInformation(loaded.model)).toBe(loaded.model);
		const again = await loadDocx(
			await loaded.save(removeDocumentInformation(loaded.model, ['properties'])),
		);
		const allowed = allowPersonalInformation(again.model);
		expect(allowed.packageInformation).toEqual({
			customXmlParts: ['customXml/item1.xml'],
			template: 'Normal.dotm',
		});
		const bytes = await again.save(
			{ ...allowed, comments: allowed.comments!.map((c) => ({ ...c, author: REVIEWER })) },
			undefined,
			{ modified: { author: REVIEWER } },
		);
		const parts = await xmlParts(bytes);
		expect(parts.get('word/settings.xml')).not.toMatch(/removePersonal|removeDate/);
		expect(parts.get('word/comments.xml')).toContain(`w:author="${REVIEWER}"`);
		expect(parts.get('docProps/core.xml')).toContain(REVIEWER);
		// What the removal took does not come back.
		expect(parts.get('word/document.xml')).toContain('w:author="Author"');
	});

	it('keeps the name a Word in another language gave a removed author', () => {
		// 83: a French Word wrote "Auteur", 3038 a Chinese one "作者"; every later save rewrote
		// each comment as "Author".
		expect(
			scrubPersonalXml(
				`<w:comment w:id="0" w:author="Auteur" w:initials="A"/><w:ins w:id="1" w:author='Autor'/><w:del w:id="2" w:author="Jane Roe"/><w:comment w:id="3" w:author="作者"/>`,
				false,
			),
		).toBe(
			`<w:comment w:id="0" w:author="Auteur" w:initials="A"/><w:ins w:id="1" w:author='Autor'/><w:del w:id="2" w:author="Author"/><w:comment w:id="3" w:author="作者"/>`,
		);
	});

	it('removes custom XML data parts and their relationships', async () => {
		const { parts, reloaded } = await removeAndSave(['customXml']);
		expect(findings(reloaded, 'customXml')).toEqual([]);
		expect([...parts.keys()].some((name) => name.startsWith('customXml/'))).toBe(false);
		expect(parts.get('word/_rels/document.xml.rels')).not.toContain('customXml');
		expect(parts.get('[Content_Types].xml')).not.toContain('itemProps1');
		// Other categories are left alone.
		expect(parts.get('word/people.xml')).toContain(AUTHOR);
	});

	it('empties headers and footers but keeps their parts and formatting', async () => {
		const { parts, reloaded } = await removeAndSave(['headersFooters']);
		expect(findings(reloaded, 'headersFooters')).toEqual([]);
		expect(parts.get('word/header1.xml')).toMatch(/<w:pStyle w:val="Header"\/>/);
		expect(parts.get('word/header1.xml')).not.toContain('Header text');
		expect(parts.get('word/footer1.xml')).not.toContain('Footer text');
		expect(parts.get('word/document.xml')).toMatch(/headerReference[^>]*default/);
	});

	it('deletes hidden text and keeps its paragraph', async () => {
		const { parts, reloaded } = await removeAndSave(['hiddenText']);
		expect(findings(reloaded, 'hiddenText')).toEqual([]);
		const document = parts.get('word/document.xml')!;
		expect(document).not.toMatch(/hidden words|w:vanish/);
		expect(document).toContain('Shown');
	});

	it('removes text hidden by character and paragraph styles but retains explicit visible overrides', async () => {
		const zip = new JSZip();
		zip.file(
			'word/styles.xml',
			`<w:styles xmlns:w="${WORD_NS}">
			<w:style w:type="character" w:styleId="HiddenBase"><w:rPr><w:vanish/></w:rPr></w:style>
			<w:style w:type="character" w:styleId="HiddenChar"><w:basedOn w:val="HiddenBase"/></w:style>
			<w:style w:type="paragraph" w:styleId="HiddenPara"><w:rPr><w:vanish/></w:rPr></w:style>
		</w:styles>`,
		);
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body>
			<w:p><w:r><w:rPr><w:vanish/></w:rPr><w:t>Direct hidden</w:t></w:r>
			<w:r><w:rPr><w:rStyle w:val="HiddenChar"/></w:rPr><w:t>Inherited character hidden</w:t></w:r>
			<w:r><w:rPr><w:rStyle w:val="HiddenChar"/><w:vanish w:val="0"/></w:rPr><w:t>Visible character override</w:t></w:r>
			<w:r><w:t>Plain visible</w:t></w:r></w:p>
			<w:p><w:pPr><w:pStyle w:val="HiddenPara"/></w:pPr>
			<w:r><w:t>Inherited paragraph hidden</w:t></w:r>
			<w:r><w:rPr><w:vanish w:val="0"/></w:rPr><w:t>Visible paragraph override</w:t></w:r>
			</w:p><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(findings(loaded.model, 'hiddenText')).toEqual([{ kind: 'hiddenText', count: 3 }]);
		const cleaned = removeDocumentInformation(loaded.model, ['hiddenText']);
		const saved = await loaded.save(cleaned);
		expect(findings((await loadDocx(saved)).model, 'hiddenText')).toEqual([]);
		const document = (await xmlParts(saved)).get('word/document.xml');
		expect(document).not.toMatch(/Direct hidden|Inherited (character|paragraph) hidden/);
		expect(document).toContain('Visible character override');
		expect(document).toContain('Visible paragraph override');
		expect(document).toContain('Plain visible');
	});

	it('removes everything, leaving nothing to report', async () => {
		const { reloaded } = await removeAndSave(INSPECTION_CATEGORIES);
		expect(inspectDocument(reloaded).every((entry) => !entry.findings.length)).toBe(true);
	});

	it('leaves the model unchanged when a category has nothing to remove', async () => {
		const { model } = await loadDocx(await inspectFixture());
		const clean = removeDocumentInformation(model, ['customXml', 'hiddenText', 'headersFooters']);
		expect(removeDocumentInformation(clean, ['customXml'])).toBe(clean);
	});
});

describe('collapsed headings and text hidden by a character style (Word 16.0.20625)', () => {
	it('reports and expands the headings Word saved collapsed', async () => {
		// Word saved "Head A" and "Head B" collapsed (`w15:collapsed`); its Collapsed Headings
		// inspector found them and its removal wrote the two headings without the mark.
		const bytes = await readFile(
			new URL('./__fixtures__/inspect/collapsed-headings.docx', import.meta.url),
		);
		const loaded = await loadDocx(new Uint8Array(bytes));
		expect(collapsedHeadingIds(loaded.model).length).toBe(2);
		const expanded = expandCollapsedHeadings(loaded.model);
		expect(collapsedHeadingIds(expanded).length).toBe(0);
		const saved = await loaded.save(expanded);
		const document = (await xmlParts(saved)).get('word/document.xml')!;
		expect(document).not.toContain('collapsed');
		expect(document).toMatch(/<w:pStyle w:val="Heading1"\/><\/w:pPr><w:r><w:t>Head A/);
		expect(collapsedHeadingIds((await loadDocx(saved)).model).length).toBe(0);
		// Unchanged paragraphs keep the mark when a document is saved untouched.
		const again = await loadDocx(await loaded.save(loaded.model));
		expect(collapsedHeadingIds(again.model).length).toBe(2);
	});

	it('saves expanded headings whose paragraphs an editor rebuilt without the mark', async () => {
		const bytes = await readFile(
			new URL('./__fixtures__/inspect/collapsed-headings.docx', import.meta.url),
		);
		const loaded = await loadDocx(new Uint8Array(bytes));
		const rebuilt = (list: string[]) => ({
			...loaded.model,
			packageInformation: { ...loaded.model.packageInformation, collapsedHeadings: list },
			blocks: loaded.model.blocks.map((block) => {
				if (block.type !== 'paragraph') return block;
				const { collapsed: _collapsed, ...rest } = block;
				return rest;
			}),
		});
		const ids = loaded.model.packageInformation!.collapsedHeadings!;
		expect(ids).toHaveLength(2);
		expect(findings(rebuilt(ids), 'collapsedHeadings')).toEqual([
			{ kind: 'collapsedHeadings', count: 2 },
		]);
		const kept = await loadDocx(await loaded.save(rebuilt(ids)));
		expect(collapsedHeadingIds(kept.model)).toHaveLength(2);
		const saved = await loaded.save(rebuilt([]));
		expect((await xmlParts(saved)).get('word/document.xml')).not.toContain('collapsed');
		// Removing the personal information keeps the headings as they are.
		const anonymous = removeDocumentInformation(loaded.model, ['properties']);
		expect(collapsedHeadingIds(anonymous)).toHaveLength(2);
	});

	it('removes hidden text in a text box', () => {
		const box: Paragraph = {
			type: 'paragraph',
			id: 'box',
			runs: [{ text: 'shown ' }, { text: 'HIDBOX', vanish: true }],
		};
		const model = createDocument();
		model.blocks = [
			{
				type: 'paragraph',
				id: 'p',
				runs: [
					{
						text: '',
						image: {
							relId: '',
							partName: '',
							contentType: 'application/octet-stream',
							widthPx: 100,
							heightPx: 40,
							textBoxContent: { blocks: [box] },
						},
					},
				],
			},
		];
		expect(findings(model, 'hiddenText')).toEqual([{ kind: 'hiddenText', count: 1 }]);
		const cleaned = removeDocumentInformation(model, ['hiddenText']);
		expect(findings(cleaned, 'hiddenText')).toEqual([]);
		expect(JSON.stringify(cleaned)).not.toContain('HIDBOX');
		expect(JSON.stringify(cleaned)).toContain('shown ');
	});

	it('does not count a collapsed mark that is turned off', async () => {
		const zip = await JSZip.loadAsync(
			await readFile(new URL('./__fixtures__/inspect/collapsed-headings.docx', import.meta.url)),
		);
		const xml = await zip.file('word/document.xml')!.async('string');
		const off = xml.replace(/<w15:collapsed\s*\/>/, '<w15:collapsed w:val="0"/>');
		expect(off).not.toBe(xml);
		zip.file('word/document.xml', off);
		const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(collapsedHeadingIds(model).length).toBe(1);
	});

	it('removes text hidden by a character style in tables, headers and notes', async () => {
		const zip = new JSZip();
		zip.file(
			'word/styles.xml',
			`<w:styles xmlns:w="${WORD_NS}"><w:style w:type="character" w:styleId="Hid"><w:rPr><w:vanish/></w:rPr></w:style></w:styles>`,
		);
		const hidden = (text: string) =>
			`<w:r><w:rPr><w:rStyle w:val="Hid"/></w:rPr><w:t>${text}</w:t></w:r>`;
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body><w:tbl><w:tr><w:tc><w:p><w:r><w:t>cell </w:t></w:r>${hidden('HIDCELL')}</w:p></w:tc></w:tr></w:tbl><w:p><w:r><w:t>body</w:t></w:r></w:p><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const note = (id: string, text: string): Paragraph => ({
			type: 'paragraph',
			id,
			runs: [{ text }, { text: 'HIDNOTE', style: 'Hid' }],
		});
		const model = { ...loaded.model, footnotes: [{ id: '1', blocks: [note('n', 'note ')] }] };
		expect(findings(model as typeof loaded.model, 'hiddenText')).toEqual([
			{ kind: 'hiddenText', count: 2 },
		]);
		const cleaned = removeDocumentInformation(model as typeof loaded.model, ['hiddenText']);
		expect(findings(cleaned, 'hiddenText')).toEqual([]);
		const table = cleaned.blocks[0] as { rows: { paragraphs: Paragraph[] }[][] };
		expect(table.rows[0]![0]!.paragraphs[0]!.runs.map((run) => run.text)).toEqual(['cell ']);
		expect(cleaned.footnotes![0]!.blocks[0]).toMatchObject({ runs: [{ text: 'note ' }] });
	});

	it('removes objects formatted as invisible and leaves the others', async () => {
		const picture = (hidden: string) =>
			`<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="9525" cy="9525"/><wp:docPr id="1" name="Object"${hidden}/></wp:inline></w:drawing></w:r>`;
		const zip = new JSZip();
		zip.file(
			'word/document.xml',
			`<w:document xmlns:w="${WORD_NS}"><w:body><w:p><w:r><w:t>text</w:t></w:r>${picture(' hidden="1"')}${picture(' hidden="0"')}</w:p><w:tbl><w:tr><w:tc><w:p>${picture(' hidden="true"')}</w:p></w:tc></w:tr></w:tbl><w:p/><w:sectPr/></w:body></w:document>`,
		);
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		expect(findings(loaded.model, 'invisibleContent')).toEqual([
			{ kind: 'invisibleObjects', count: 2 },
		]);
		const cleaned = removeDocumentInformation(loaded.model, ['invisibleContent']);
		expect(findings(cleaned, 'invisibleContent')).toEqual([]);
		const saved = await loadDocx(await loaded.save(cleaned));
		expect(findings(saved.model, 'invisibleContent')).toEqual([]);
		const [paragraph] = saved.model.blocks as Paragraph[];
		expect(paragraph!.runs.filter((run) => run.image)).toHaveLength(1);
		expect(paragraph!.runs[0]!.text).toBe('text');
	});
});
