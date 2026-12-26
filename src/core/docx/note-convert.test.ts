import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { convertNotes, loadDocx, type DocumentModel, type Paragraph } from './index';
import { withImportedContent } from './imported-content';
import { at, expectParagraph } from './test-support/access';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const PNG = Uint8Array.from(
	Buffer.from(
		'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=',
		'base64',
	),
);
const ns = `xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}"`;
const reference = (kind: string, id: string, style: string) =>
	`<w:r><w:rPr><w:rStyle w:val="${style}"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
const note = (kind: 'footnote' | 'endnote', id: string, body: string) => {
	const cap = kind === 'footnote' ? 'Footnote' : 'Endnote';
	return `<w:${kind} w:id="${id}"><w:p><w:pPr><w:pStyle w:val="${cap}Text"/></w:pPr><w:r><w:rPr><w:rStyle w:val="${cap}Reference"/></w:rPr><w:${kind}Ref/></w:r>${body}</w:p></w:${kind}>`;
};
const separators = (kind: string) =>
	`<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const picture = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="7" name="Picture 7"/><a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:blipFill><a:blip r:embed="rId9"/></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
const style = (type: string, id: string) =>
	`<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/></w:style>`;

/** Shaped like Word 16's own output: two footnotes, one endnote, both note style sets. */
async function fixture(): Promise<Uint8Array> {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${ns}><w:body><w:p>${text('Alpha claim.')}${reference('footnote', '1', 'FootnoteReference')}${text(' Beta claim.')}${reference('endnote', '1', 'EndnoteReference')}</w:p><w:tbl><w:tr><w:tc><w:p>${text('Gamma claim.')}${reference('footnote', '2', 'FootnoteReference')}</w:p></w:tc></w:tr></w:tbl><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/footnotes.xml',
		`<w:footnotes ${ns}>${separators('footnote')}${note('footnote', '1', `${text(' First foot, ')}<w:hyperlink r:id="rId8">${text('source')}</w:hyperlink>${picture}`)}${note('footnote', '2', text(' Second foot.'))}</w:footnotes>`,
	);
	zip.file(
		'word/_rels/footnotes.xml.rels',
		`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId8" Type="${R}/hyperlink" Target="https://example.com/source" TargetMode="External"/><Relationship Id="rId9" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
	);
	zip.file('word/media/image1.png', PNG);
	zip.file(
		'word/endnotes.xml',
		`<w:endnotes ${ns}>${separators('endnote')}${note('endnote', '1', text(' Only end.'))}</w:endnotes>`,
	);
	zip.file(
		'word/styles.xml',
		`<w:styles ${ns}>${style('paragraph', 'FootnoteText')}${style('character', 'FootnoteReference')}${style('paragraph', 'EndnoteText')}${style('character', 'EndnoteReference')}</w:styles>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

const references = (model: DocumentModel) => {
	const found: string[] = [];
	const visit = (paragraph: Paragraph) => {
		for (const run of paragraph.runs)
			if (run.noteReference)
				found.push(`${run.noteReference.kind}:${run.noteReference.id}:${run.style ?? ''}`);
	};
	for (const block of model.blocks)
		if (block.type === 'paragraph') visit(block);
		else for (const row of block.rows) for (const cell of row) cell.paragraphs.forEach(visit);
	return found;
};
const noteText = (blocks: { blocks: unknown[] }) =>
	expectParagraph(blocks.blocks[0] as Paragraph)
		.runs.map((run) => run.text)
		.join('');

describe('convertNotes', () => {
	it('converts every footnote to an endnote, keeping links and pictures', async () => {
		const loaded = await loadDocx(await fixture());
		const { model, plan } = convertNotes(loaded.model, 'footnotesToEndnotes');
		expect(plan.skipped).toEqual([]);
		expect(model.footnotes).toEqual([]);
		expect(model.endnotes!.map((item) => item.id)).toEqual(['1', '2', '3']);
		expect(references(model)).toEqual([
			'endnote:2:EndnoteReference',
			'endnote:1:EndnoteReference',
			'endnote:3:EndnoteReference',
		]);
		const moved = at(model.endnotes, 1);
		const paragraph = expectParagraph(moved.blocks[0]);
		expect(paragraph.style).toBe('EndnoteText');
		expect(paragraph.id.startsWith('en2-')).toBe(true);
		expect(paragraph.runs[0]).toMatchObject({ noteMark: 'endnote', style: 'EndnoteReference' });

		const bytes = await loaded.save(model);
		const zip = await JSZip.loadAsync(bytes);
		const footnotes = await zip.file('word/footnotes.xml')!.async('string');
		expect(footnotes).not.toMatch(/<w:footnote w:id="[12]"/);
		expect(footnotes).toContain('<w:separator/>');
		const endnotes = await zip.file('word/endnotes.xml')!.async('string');
		expect(endnotes).toMatch(
			/<w:endnote w:id="2"><w:p><w:pPr><w:pStyle w:val="EndnoteText"\/><\/w:pPr><w:r><w:rPr><w:rStyle w:val="EndnoteReference"\/><\/w:rPr><w:endnoteRef\/>/,
		);
		const rels = await zip.file('word/_rels/endnotes.xml.rels')!.async('string');
		expect(rels).toContain('Target="https://example.com/source"');
		expect(rels).toContain('Target="media/image1.png"');
		const document = await zip.file('word/document.xml')!.async('string');
		expect(document).not.toContain('footnoteReference');
		expect(document).toContain(
			'<w:rStyle w:val="EndnoteReference"/></w:rPr><w:endnoteReference w:id="2"/>',
		);

		const reopened = (await loadDocx(bytes)).model;
		expect(reopened.footnotes).toEqual([]);
		expect(reopened.endnotes!.map(noteText)).toEqual([
			' Only end.',
			' First foot, source',
			' Second foot.',
		]);
		const runs = expectParagraph(at(reopened.endnotes, 1).blocks[0]).runs;
		expect(runs.find((run) => run.link)?.link?.href).toBe('https://example.com/source');
		expect(runs.find((run) => run.image)?.image?.partName).toBe('word/media/image1.png');
		expect(references(reopened)).toEqual(references(model));
	});

	it('swaps footnotes and endnotes', async () => {
		const loaded = await loadDocx(await fixture());
		const { model } = convertNotes(loaded.model, 'swap');
		expect(model.footnotes!.map(noteText)).toEqual([' Only end.']);
		expect(model.endnotes!.map(noteText)).toEqual([' First foot, source', ' Second foot.']);
		expect(references(model)).toEqual([
			'endnote:2:EndnoteReference',
			'footnote:3:FootnoteReference',
			'endnote:3:EndnoteReference',
		]);
		const reopened = (await loadDocx(await loaded.save(model))).model;
		expect(reopened.footnotes!.map(noteText)).toEqual([' Only end.']);
		expect(reopened.endnotes!.map(noteText)).toEqual([' First foot, source', ' Second foot.']);
		expect(references(reopened)).toEqual(references(model));
	});

	it('converts one note and leaves the others', async () => {
		const loaded = await loadDocx(await fixture());
		const { model } = convertNotes(loaded.model, { kind: 'footnote', id: '1' });
		expect(model.footnotes!.map((item) => item.id)).toEqual(['2']);
		expect(model.endnotes!.map(noteText)).toEqual([' Only end.', ' First foot, source']);
		expect(references(model)).toEqual([
			'endnote:2:EndnoteReference',
			'endnote:1:EndnoteReference',
			'footnote:2:FootnoteReference',
		]);
		const back = convertNotes(model, { kind: 'endnote', id: '2' }, { endnote: ['1'] }).model;
		expect(references(back)[0]).toBe('footnote:3:FootnoteReference');
		const reopened = (await loadDocx(await loaded.save(back))).model;
		expect(reopened.footnotes!.map(noteText)).toEqual([' Second foot.', ' First foot, source']);
		expect(reopened.endnotes!.map(noteText)).toEqual([' Only end.']);
	});

	it('keeps the source styles when the document lacks the counterparts, and never reuses reserved ids', async () => {
		const loaded = await loadDocx(await fixture());
		const bare: DocumentModel = { ...loaded.model };
		delete bare.paragraphStyles;
		delete bare.characterStyles;
		const { model } = convertNotes(bare, 'endnotesToFootnotes', { footnote: ['7'] });
		const moved = at(model.footnotes, 2);
		expect(moved.id).toBe('8');
		expect(expectParagraph(moved.blocks[0]).style).toBe('EndnoteText');
		expect(references(model)[1]).toBe('footnote:8:EndnoteReference');
		expect(model.endnotes).toEqual([]);
	});

	describe('with drawings only the file has', () => {
		const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
		const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
		const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart';
		const chart = `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="7" name="Chart 7"/><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" r:id="rId1"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;
		const shape = `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="8" name="Shape 8"/><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:spPr><a:prstGeom prst="ellipse"/></wps:spPr><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:inline></w:drawing></mc:Choice></mc:AlternateContent></w:r>`;
		const drawings = async () => {
			const zip = await JSZip.loadAsync(await fixture());
			zip.file(
				'word/footnotes.xml',
				`<w:footnotes ${ns} xmlns:mc="${MC}" xmlns:wps="${WPS}" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" mc:Ignorable="w14">${separators('footnote')}${note('footnote', '1', text(' Chart ') + chart + shape)}${note('footnote', '2', text(' Second foot.'))}</w:footnotes>`,
			);
			zip.file(
				'word/_rels/footnotes.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/chart" Target="charts/chart1.xml"/></Relationships>`,
			);
			// The id the chart had is taken in the other part.
			zip.file(
				'word/_rels/endnotes.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`,
			);
			zip.file(
				'word/charts/chart1.xml',
				`<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea/></c:chart></c:chartSpace>`,
			);
			return loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		};
		const saved = { footnote: ['1', '2'], endnote: ['1'] };
		const part = async (bytes: Uint8Array, name: string) =>
			(await JSZip.loadAsync(bytes)).file(name)!.async('string');

		it('moves them as written, with their relationships', async () => {
			const loaded = await drawings();
			const { model, plan } = convertNotes(loaded.model, 'footnotesToEndnotes', saved);
			expect(plan.skipped).toEqual([]);
			const bytes = await loaded.save(model);
			const endnotes = await part(bytes, 'word/endnotes.xml');
			expect(endnotes).toContain('<w:endnoteRef/>');
			expect(endnotes).not.toContain('footnoteRef');
			expect(endnotes).toContain('w:val="EndnoteText"');
			expect(endnotes).toContain('<mc:Choice Requires="wps">');
			expect(endnotes).toContain(`xmlns:wps="${WPS}"`);
			const id = /<c:chart [^>]*r:id="([^"]+)"/.exec(endnotes)![1]!;
			expect(id).not.toBe('rId1');
			expect(await part(bytes, 'word/_rels/endnotes.xml.rels')).toMatch(
				new RegExp(`Id="${id}"[^>]*Target="charts/chart1.xml"`),
			);
			expect(await part(bytes, 'word/footnotes.xml')).not.toContain('chart');
			const reopened = (await loadDocx(bytes)).model;
			const images = expectParagraph(at(reopened.endnotes, 1).blocks[0]).runs.filter(
				(run) => run.image,
			);
			expect(images).toHaveLength(2);
		});

		it('keeps them through an edit, and through a second move back', async () => {
			const loaded = await drawings();
			const once = convertNotes(loaded.model, { kind: 'footnote', id: '1' }, saved).model;
			const moved = at(once.endnotes, 1);
			const back = convertNotes(once, { kind: 'endnote', id: moved.id }, saved).model;
			const own = at(back.footnotes, 1);
			expect(own.movedFrom).toEqual({ kind: 'footnote', id: '1', as: own.id });
			const paragraph = expectParagraph(own.blocks[0]);
			paragraph.runs = paragraph.runs.map((run) =>
				run.text === ' Chart ' ? { ...run, text: ' Edited ' } : run,
			);
			const footnotes = await part(await loaded.save(back), 'word/footnotes.xml');
			expect(footnotes).toContain(' Edited ');
			expect(footnotes).toContain('<c:chart');
			expect(footnotes).toContain('prst="ellipse"');
			expect(footnotes).not.toContain('endnoteRef');
		});

		it('takes an altChunk along, on the page and in the file', async () => {
			const zip = await JSZip.loadAsync(await fixture());
			const chunk = '<w:altChunk r:id="rId1"/>';
			const own = note('footnote', '1', text(' Before'));
			zip.file(
				'word/footnotes.xml',
				`<w:footnotes ${ns}>${separators('footnote')}${own.replace('</w:footnote>', `${chunk}<w:p>${text('After')}</w:p></w:footnote>`)}${note('footnote', '2', text(' Second foot.'))}</w:footnotes>`,
			);
			zip.file(
				'word/_rels/footnotes.xml.rels',
				`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/aFChunk" Target="chunk.txt"/></Relationships>`,
			);
			zip.file('word/chunk.txt', 'Imported');
			zip.file(
				'[Content_Types].xml',
				'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="txt" ContentType="text/plain"/><Default Extension="png" ContentType="image/png"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
			);
			const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
			expect(loaded.model.importedContent?.[0]?.story).toBe('footnote:1');
			const { model } = convertNotes(loaded.model, 'footnotesToEndnotes');
			const shown = at(withImportedContent(model).endnotes, 1).blocks.map((block) =>
				noteText({ blocks: [block] }),
			);
			expect(shown).toEqual([' Before', 'Imported', 'After']);
			const bytes = await loaded.save(model);
			const id = /<w:altChunk [^>]*r:id="([^"]+)"/.exec(
				await part(bytes, 'word/endnotes.xml'),
			)![1]!;
			expect(await part(bytes, 'word/_rels/endnotes.xml.rels')).toMatch(
				new RegExp(`Id="${id}"[^>]*Target="chunk.txt"`),
			);
			expect(await part(bytes, 'word/chunk.txt')).toBe('Imported');
			const again = (await loadDocx(bytes)).model;
			expect(again.importedContent?.[0]?.story).toBe('endnote:2');
		});

		it('converts notes with SmartArt, and saves a note whose source is made up', async () => {
			const loaded = await drawings();
			const image = expectParagraph(at(loaded.model.footnotes, 0).blocks[0]).runs.find(
				(run) => run.image,
			)!.image!;
			const other = structuredClone(loaded.model);
			Object.assign(image, { diagram: {} });
			expect(convertNotes(loaded.model, 'footnotesToEndnotes', saved).plan.skipped).toEqual([]);
			const notes = [
				...other.endnotes!,
				{
					id: '9',
					blocks: [{ id: 'q', type: 'paragraph', style: 'Normal', runs: [{ text: 'x' }] }],
					movedFrom: { kind: 'x' },
				},
			];
			const model = { ...other, endnotes: notes } as unknown as DocumentModel;
			const again = await drawings();
			await expect(again.save(model)).resolves.toBeInstanceOf(Uint8Array);
		});
	});

	it('converts newly added shapes and inserted SmartArt without source XML', async () => {
		const loaded = await loadDocx(await fixture());
		const para = expectParagraph(at(loaded.model.footnotes, 0).blocks[0]);
		const smartArtRun = {
			text: '',
			image: {
				relId: '',
				partName: '',
				widthPx: 120,
				heightPx: 80,
				contentType: 'image/png',
			},
		};
		Object.assign(smartArtRun.image, { diagram: { inserted: true } });
		para.runs.push(
			{
				text: '',
				image: {
					relId: '',
					partName: '',
					widthPx: 60,
					heightPx: 40,
					contentType: 'image/png',
					shape: { preset: 'rect', editable: true },
				},
			},
			smartArtRun,
		);
		const { plan } = convertNotes(loaded.model, 'footnotesToEndnotes');
		expect(plan.skipped).toEqual([]);
	});

	it('leaves notes with source-only drawings in place and reports them', async () => {
		const loaded = await loadDocx(await fixture());
		const image = expectParagraph(at(loaded.model.footnotes, 0).blocks[0]).runs.find(
			(run) => run.image,
		)!.image!;
		image.unsupported = 'Chart';
		const { model, plan } = convertNotes(loaded.model, 'footnotesToEndnotes');
		expect(plan.skipped).toEqual([{ kind: 'footnote', id: '1' }]);
		expect(model.footnotes!.map((item) => item.id)).toEqual(['1']);
		expect(references(model)[0]).toBe('footnote:1:FootnoteReference');
	});
});
