import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx, type DocumentModel, type Paragraph } from './index';
import { at, expectParagraph, must } from './test-support/access';

const w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const r = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const cloneModel = (model: DocumentModel): DocumentModel => structuredClone(model);

/** Two sections sharing header1.xml, plus a footer with a PAGE field. */
async function fixture(): Promise<Uint8Array> {
	const zip = new JSZip();
	const refs = `<w:headerReference w:type="default" r:id="rId1"/><w:footerReference w:type="default" r:id="rId2"/>`;
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${w}" xmlns:r="${r}"><w:body><w:p><w:pPr><w:sectPr>${refs}<w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p><w:sectPr>${refs}<w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${r}/header" Target="header1.xml"/><Relationship Id="rId2" Type="${r}/footer" Target="footer1.xml"/></Relationships>`,
	);
	zip.file(
		'word/header1.xml',
		`<w:hdr xmlns:w="${w}"><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>Draft</w:t></w:r></w:p></w:hdr>`,
	);
	zip.file(
		'word/footer1.xml',
		`<w:ftr xmlns:w="${w}"><w:p><w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p></w:ftr>`,
	);
	return zip.generateAsync({ type: 'uint8array' });
}

/** Applies `edit` to every section's default header (they all reference one part). */
/** The first paragraph of a section's default header. */
function headerParagraph(model: DocumentModel, sectionIndex: number): Paragraph {
	const header = must(at(model.sections, sectionIndex).headers?.default, 'default header');
	return expectParagraph(header.blocks[0]);
}

function editHeader(model: DocumentModel, edit: (paragraph: Paragraph) => void) {
	for (const section of model.sections ?? [])
		edit(expectParagraph(must(section.headers?.default, 'default header').blocks[0]));
}

describe('header and footer editing', () => {
	it('gives a new part a free name where it has none that a part can have', async () => {
		const loaded = await loadDocx(await fixture());
		const model = cloneModel(loaded.model);
		const part = (partName: string, text: string) => ({
			partName,
			blocks: [{ type: 'paragraph' as const, id: text, runs: [{ text }] }],
		});
		const [one, two] = [at(model.sections, 0), at(model.sections, 1)];
		one.headers = { ...one.headers, first: part('word/document.xml', 'top') };
		one.footers = { ...one.footers, first: part('word/document.xml', 'bottom') };
		// A footer cannot be the part of a header, not even of one the file has.
		two.footers = { default: part('word/header1.xml', 'kept') };
		two.headers = { ...two.headers, even: part('../up.xml', 'even') };
		two.headers.default = one.headers.default!;
		const { model: again } = await loadDocx(await loaded.save(model));
		const textOf = (slot: { blocks: DocumentModel['blocks'] } | undefined) =>
			expectParagraph(must(slot, 'part').blocks[0])
				.runs.map(({ text }) => text)
				.join('');
		const sections = must(again.sections, 'sections');
		expect(textOf(sections[0]!.headers?.first)).toBe('top');
		expect(textOf(sections[0]!.footers?.first)).toBe('bottom');
		expect(textOf(sections[1]!.headers?.even)).toBe('even');
		expect(textOf(sections[1]!.footers?.default)).toBe('kept');
		expect(textOf(sections[1]!.headers?.default)).toBe('Draft');
	});

	it('removes a local reference when linking and preserves copied XML and relationships when unlinking', async () => {
		const input = await JSZip.loadAsync(await fixture());
		const sourceXml = (await input.file('word/header1.xml')!.async('string')).replace(
			'<w:hdr ',
			'<w:hdr data-preserved="yes" ',
		);
		input.file('word/header1.xml', sourceXml);
		const rels = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdKeep" Type="${r}/hyperlink" Target="https://example.com/" TargetMode="External"/></Relationships>`;
		input.file('word/_rels/header1.xml.rels', rels);
		const loaded = await loadDocx(await input.generateAsync({ type: 'uint8array' }));
		const linked = cloneModel(loaded.model);
		delete linked.sections![1]!.headers!.default;
		const linkedBytes = await loaded.save(linked);
		const linkedZip = await JSZip.loadAsync(linkedBytes);
		expect(
			(await linkedZip.file('word/document.xml')!.async('string')).match(/<w:headerReference/g),
		).toHaveLength(1);
		const unlinked = cloneModel(linked);
		unlinked.sections![1]!.headers!.default = {
			...structuredClone(loaded.model.sections![0]!.headers!.default!),
			partName: 'word/header2.xml',
			sourcePartName: 'word/header1.xml',
		};
		const saved = await loaded.save(unlinked);
		const copied = await JSZip.loadAsync(saved);
		expect(await copied.file('word/header2.xml')!.async('string')).toBe(sourceXml);
		expect(await copied.file('word/_rels/header2.xml.rels')!.async('string')).toBe(rels);
		expect((await loadDocx(saved)).model.sections![1]!.headers!.default!.partName).toBe(
			'word/header2.xml',
		);
	});
	/** The fixture with its header and footer shown as `slot`. */
	async function shownAs(
		slot: 'default' | 'first' | 'even',
		relationships = '',
	): Promise<Uint8Array> {
		const zip = await JSZip.loadAsync(await fixture());
		const change = async (name: string, edit: (xml: string) => string) =>
			zip.file(name, edit(await zip.file(name)!.async('string')));
		await change('word/document.xml', (xml) =>
			xml.replaceAll('w:type="default"', `w:type="${slot}"`),
		);
		await change('word/_rels/document.xml.rels', (xml) =>
			xml.replace('<Relationship ', `${relationships}<Relationship `),
		);
		return zip.generateAsync({ type: 'uint8array' });
	}
	it.each([
		['headers', 'default', 1],
		['headers', 'first', 1],
		['headers', 'even', 1],
		['footers', 'default', 1],
		['footers', 'first', 1],
		['headers', 'default', 2],
		['footers', 'default', 2],
	] as const)(
		'keeps the %s (%s) of %i new sections when the section after them gets its own',
		async (kind, slot, breaks) => {
			const loaded = await loadDocx(await shownAs(slot));
			const model = cloneModel(loaded.model);
			const [first, last] = [at(model.sections, 0), at(model.sections, 1)];
			// Breaks at the start of the last section, whose header or footer is then unlinked.
			const ids = Array.from({ length: breaks }, (_, index) => `new${index}`);
			model.blocks.splice(
				1,
				0,
				...ids.map((id) => ({ type: 'paragraph' as const, id, runs: [{ text: id }] })),
			);
			const content = must(last[kind]?.[slot], kind);
			const old = must(content.partName, 'part name');
			const own = old.replace('1', '2');
			model.sections = [
				first,
				...ids.map((id) => ({ ...structuredClone(last), endsAtBlockId: id })),
				{ ...last, [kind]: { [slot]: { ...content, sourcePartName: old, partName: own } } },
			];
			const { model: saved } = await loadDocx(await loaded.save(model));
			expect(saved.sections?.map((section) => section[kind]?.[slot]?.partName)).toEqual([
				old,
				...ids.map(() => old),
				own,
			]);
		},
	);
	it('refers a new section to no part outside the package', async () => {
		const outside = `<Relationship Id="rId9" Type="${r}/header" Target="header1.xml" TargetMode="External"/>`;
		for (const relationships of [outside, outside.replace('rId9', 'rId0')]) {
			const loaded = await loadDocx(await shownAs('default', relationships));
			const model = cloneModel(loaded.model);
			const last = at(model.sections, 1);
			model.blocks.splice(1, 0, { type: 'paragraph', id: 'new', runs: [{ text: 'New' }] });
			model.sections!.splice(1, 0, { ...structuredClone(last), endsAtBlockId: 'new' });
			const saved = await JSZip.loadAsync(await loaded.save(model));
			const xml = await saved.file('word/document.xml')!.async('string');
			expect(xml.match(/<w:headerReference[^>]*r:id="rId1"/g)).toHaveLength(3);
			expect(xml).not.toMatch(/rId[09]"/);
		}
	});
	it('copies a new header from no part but a header or footer', async () => {
		const input = await JSZip.loadAsync(await fixture());
		input.file('word/private.xml', '<private>x</private>');
		const loaded = await loadDocx(await input.generateAsync({ type: 'uint8array' }));
		const model = cloneModel(loaded.model);
		model.sections![1]!.headers!.default = {
			partName: 'word/header2.xml',
			sourcePartName: 'word/private.xml',
			blocks: [{ type: 'paragraph', id: 'h', runs: [{ text: 'New' }] }],
		};
		const saved = await JSZip.loadAsync(await loaded.save(model));
		const header = await saved.file('word/header2.xml')!.async('string');
		expect(header).toContain('>New<');
		expect(header).not.toContain('private');
	});
	it('rewrites only the edited header part and keeps its formatting', async () => {
		const original = await fixture();
		const loaded = await loadDocx(original);
		expect(at(loaded.model.sections, 0).headers?.default?.partName).toBe('word/header1.xml');
		editHeader(loaded.model, (paragraph) => {
			at(paragraph.runs, 0).text = 'Final';
		});
		const saved = await loaded.save(loaded.model);
		const zip = await JSZip.loadAsync(saved);
		const header = await zip.file('word/header1.xml')!.async('string');
		expect(header).toContain('Final');
		expect(header).toContain('<w:jc w:val="right"/>');
		expect(header).toContain('<w:b/>');
		const originalZip = await JSZip.loadAsync(original);
		expect(await zip.file('word/footer1.xml')!.async('string')).toBe(
			await originalZip.file('word/footer1.xml')!.async('string'),
		);
		const reloaded = await loadDocx(saved);
		const paragraph = headerParagraph(reloaded.model, 1);
		expect(paragraph.runs[0]).toMatchObject({ text: 'Final', bold: true });
	});

	it('requires a shared header part to be edited consistently', async () => {
		const loaded = await loadDocx(await fixture());
		// Editors work on cloned models, where the sections' copies of a shared part can diverge.
		const model = JSON.parse(JSON.stringify(loaded.model)) as DocumentModel;
		at(headerParagraph(model, 0).runs, 0).text = 'Only one';
		await expect(loaded.save(model)).rejects.toThrow(/shared by several sections/);
	});

	it('writes a new header link into the header part relationships', async () => {
		const loaded = await loadDocx(await fixture());
		editHeader(loaded.model, (paragraph) => {
			paragraph.runs[0] = { text: 'Site', link: { href: 'https://example.com/' } };
		});
		const zip = await JSZip.loadAsync(await loaded.save(loaded.model));
		const headerRels = await zip.file('word/_rels/header1.xml.rels')!.async('string');
		expect(headerRels).toContain('Target="https://example.com/"');
		expect(headerRels).toContain('TargetMode="External"');
		const header = await zip.file('word/header1.xml')!.async('string');
		const id = /<w:hyperlink[^>]*r:id="(rId\d+)"/.exec(header)?.[1];
		expect(headerRels).toContain(`Id="${id}"`);
		expect(await zip.file('word/_rels/document.xml.rels')!.async('string')).not.toContain(
			'example.com',
		);
		const reloaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const paragraph = headerParagraph(reloaded.model, 0);
		expect(paragraph.runs[0]).toMatchObject({ link: { href: 'https://example.com/' } });
	});

	it('resolves pictures in a header through the header part relationships', async () => {
		const zip = await JSZip.loadAsync(await fixture());
		zip.file(
			'word/header1.xml',
			`<w:hdr xmlns:w="${w}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="${r}"><w:p><w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="Logo" descr="Logo"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic><pic:blipFill><a:blip r:embed="rId7"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p></w:hdr>`,
		);
		zip.file(
			'word/_rels/header1.xml.rels',
			`<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId7" Type="${r}/image" Target="media/logo.png"/></Relationships>`,
		);
		zip.file('word/media/logo.png', new Uint8Array([137, 80, 78, 71]));
		const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
		const paragraph = headerParagraph(loaded.model, 0);
		expect(at(paragraph.runs, 0).image).toMatchObject({
			partName: 'word/media/logo.png',
			widthPx: 100,
			altText: 'Logo',
		});
		expect(loaded.media?.get('word/media/logo.png')).toEqual(new Uint8Array([137, 80, 78, 71]));
	});

	it('writes page size and orientation for one section and protects other properties', async () => {
		const loaded = await loadDocx(await fixture());
		const model = JSON.parse(JSON.stringify(loaded.model)) as DocumentModel;
		Object.assign(at(model.sections, 0), {
			pageWidthTwips: 15840,
			pageHeightTwips: 12240,
			orientation: 'landscape',
			columns: { count: 2, spacingTwips: 360, equalWidth: true },
		});
		const saved = await loaded.save(model);
		const xml = await (await JSZip.loadAsync(saved)).file('word/document.xml')!.async('string');
		expect(xml).toMatch(
			/<w:pPr><w:sectPr>.*w:w="15840" w:h="12240" w:orient="landscape".*<w:cols w:num="2" w:space="360"\/>.*<\/w:sectPr><\/w:pPr>/,
		);
		const reloaded = await loadDocx(saved);
		expect(at(reloaded.model.sections, 0)).toMatchObject({
			orientation: 'landscape',
			columns: { count: 2 },
		});
		expect(at(reloaded.model.sections, 1)).toMatchObject({ pageWidthTwips: 12240 });
	});
});
