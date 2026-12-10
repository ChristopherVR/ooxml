import { describe, expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from './index';
import { expectParagraph, must } from './test-support/access';
import { WORD_NS } from './xml';

const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const GLOW = '<w14:glow w14:rad="63500"><w14:schemeClr w14:val="accent1"/></w14:glow>';
const EFFECT = '<w:effect w:val="shimmer"/>';

const NS = [
	`xmlns:w="${WORD_NS}"`,
	`xmlns:w14="${W14}"`,
	'xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"',
	'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
	'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
].join(' ');
/** An inline picture whose run carries an unmodelled effect; without `rId1` it has no media part. */
const picture = (blip: string) =>
	`<w:r><w:rPr>${EFFECT}</w:rPr><w:drawing><wp:inline><wp:extent cx="1219200" cy="1219200"/><wp:docPr id="1" name="Picture 1"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="1" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>${blip}<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1219200" cy="1219200"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`;

async function load(runs: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document ${NS}><w:body><w:p>${runs}</w:p><w:sectPr/></w:body></w:document>`,
	);
	zip.file(
		'word/_rels/document.xml.rels',
		'<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/image1.png"/></Relationships>',
	);
	zip.file('word/media/image1.png', new Uint8Array([137, 80, 78, 71]));
	const loaded = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	return { loaded, paragraph: expectParagraph(loaded.model.blocks[0]) };
}
const styled = (text: string, props: string) =>
	`<w:r><w:rPr>${props}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

async function xmlOf(loaded: Awaited<ReturnType<typeof load>>['loaded']) {
	const bytes = await loaded.save(loaded.model);
	const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
	return { xml, reopened: expectParagraph((await loadDocx(bytes)).model.blocks[0]) };
}

describe('unmodelled run properties through run edits', () => {
	it('copies glow and effect to both halves of a split run', async () => {
		const { loaded, paragraph } = await load(styled('Shiny text', `<w:b/>${EFFECT}${GLOW}`));
		const original = must(paragraph.runs[0]);
		paragraph.runs = [
			{ ...original, text: 'Shiny' },
			{ ...original, text: ' text', italic: true },
		];
		const { xml, reopened } = await xmlOf(loaded);
		expect(xml.match(/<w14:glow /g)).toHaveLength(2);
		expect(xml.match(/<w:effect w:val="shimmer"\/>/g)).toHaveLength(2);
		expect(reopened.runs.map((run) => run.text).join('')).toBe('Shiny text');
	});

	it('lets typed text inherit the properties, plain or tracked', async () => {
		const { loaded, paragraph } = await load(styled('Shiny', `${EFFECT}${GLOW}`));
		const original = must(paragraph.runs[0]);
		paragraph.runs = [
			original,
			{
				...original,
				text: '!',
				revision: { id: 'tracked-1', kind: 'insert', author: 'Ada', date: '2026-10-29T00:00:00Z' },
			},
		];
		const { xml, reopened } = await xmlOf(loaded);
		expect(xml.match(/<w14:glow /g)).toHaveLength(2);
		expect(reopened.runs[1]?.revision?.kind).toBe('insert');
		expect(reopened.runs[1]?.sourceRunPropertiesXml).toContain('glow');
	});

	it('merges runs whose opaque properties are equal', async () => {
		const { loaded, paragraph } = await load(
			styled('Sh', `${EFFECT}${GLOW}`) + styled('iny', `${EFFECT}${GLOW}`),
		);
		const [a] = paragraph.runs;
		paragraph.runs = [{ ...must(a), text: 'Shiny' }];
		const { xml, reopened } = await xmlOf(loaded);
		expect(reopened.runs).toHaveLength(1);
		expect(reopened.runs[0]?.text).toBe('Shiny');
		expect(xml.match(/<w14:glow /g)).toHaveLength(1);
	});

	it('refuses to merge runs whose opaque properties differ, with a diagnostic', async () => {
		const { loaded, paragraph } = await load(
			styled('Sh', EFFECT) + styled('iny', '<w:effect w:val="sparkle"/>'),
		);
		const [a] = paragraph.runs;
		paragraph.runs = [{ ...must(a), text: 'Shiny' }];
		await expect(loaded.save(loaded.model)).rejects.toThrow(
			/Cannot edit paragraph .*changing run boundaries could drop unsupported run properties/,
		);
	});

	it('lets text be typed in a paragraph with an equation beside opaque text', async () => {
		const equation =
			'<m:oMath><m:r><w:rPr><w:rFonts w:ascii="Cambria Math"/></w:rPr><m:t>x</m:t></m:r></m:oMath>';
		const { loaded, paragraph } = await load(
			styled('Shiny', EFFECT) + equation + '<w:r><w:t xml:space="preserve"> after</w:t></w:r>',
		);
		const [shiny, ...rest] = paragraph.runs;
		const { sourceRunPropertiesXml: _source, ...plain } = must(shiny);
		// Typing after the opaque text makes a run of its own, without the opaque properties.
		paragraph.runs = [must(shiny), { ...plain, text: ' typed' }, ...rest];
		const { xml, reopened } = await xmlOf(loaded);
		expect(xml.match(/<w:effect w:val="shimmer"\/>/g)).toHaveLength(1);
		expect(xml).toContain('<m:oMath>');
		expect(reopened.runs.map((run) => run.text).join('')).toContain('Shiny typed');
		expect(reopened.runs.some((run) => run.equation)).toBe(true);
	});

	it('keeps the opaque run properties of a picture beside typed text, also resized', async () => {
		const { loaded, paragraph } = await load(
			styled('Shiny', EFFECT) + picture('<a:blip r:embed="rId1"/>') + styled(' after', ''),
		);
		const [shiny, image, after] = paragraph.runs;
		const { sourceRunPropertiesXml: _source, ...plain } = must(shiny);
		const resized = { ...must(must(image).image), widthPx: 64, heightPx: 64 };
		paragraph.runs = [
			must(shiny),
			{ ...plain, text: ' typed' },
			{ ...must(image), image: resized },
			must(after),
		];
		const { xml, reopened } = await xmlOf(loaded);
		// Once on the opaque text and once on the picture's run, never on the typed text.
		expect(xml.match(/<w:effect w:val="shimmer"\/>/g)).toHaveLength(2);
		expect(xml).toMatch(/<w:r><w:rPr><w:effect w:val="shimmer"\/><\/w:rPr><w:drawing>/);
		expect(xml).toContain('<wp:extent cx="609600" cy="609600"/>');
		expect(reopened.runs.map((run) => run.text).join('')).toBe('Shiny typed after');
	});

	it('still refuses a changed drawing whose run carries opaque properties', async () => {
		// Without a media part the drawing is matched by its whole model: a changed one cannot be
		// written from its source element, so its run properties could be lost.
		const { loaded, paragraph } = await load(
			styled('Shiny', EFFECT) + picture('<a:blip/>') + styled(' after', ''),
		);
		const [shiny, drawing, after] = paragraph.runs;
		expect(must(drawing).image?.partName).toBeFalsy();
		const { sourceRunPropertiesXml: _source, ...plain } = must(shiny);
		const changed = { ...must(must(drawing).image), widthPx: 64, heightPx: 64 };
		paragraph.runs = [
			must(shiny),
			{ ...plain, text: ' typed' },
			{ ...must(drawing), image: changed },
			must(after),
		];
		await expect(loaded.save(loaded.model)).rejects.toThrow(
			/Cannot edit paragraph .*changing run boundaries could drop unsupported run properties/,
		);
	});
});
