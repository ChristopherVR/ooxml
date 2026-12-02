import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../parse';
import { computeListLabels } from '../numbering-format';
import { convertPdf } from './index';
import { simplePdf } from '../../pdf/test-support/build';

async function convert(name: string) {
	const source = await readFile(new URL(`./__fixtures__/issue-${name}.pdf`, import.meta.url));
	const { docx } = await convertPdf(source);
	const zip = await JSZip.loadAsync(docx);
	const document = await zip.file('word/document.xml')!.async('string');
	const { model } = await loadDocx(docx);
	const paragraphs = model.blocks
		.filter((block) => block.type === 'paragraph')
		.map((paragraph) => ({ ...paragraph, text: paragraph.runs.map((run) => run.text).join('') }))
		.filter(({ text }) => text.length > 0);
	return { zip, document, model, paragraphs };
}

it.each([
	['612-widest-line', 509.35],
	['612-justified', 524.35],
] as const)('keeps the text area wide enough for %s (#612)', async (name, right) => {
	const { document, zip } = await convert(name);
	const size = Number(document.match(/<w:pgSz[^>]*w:w="(\d+)"/)?.[1]);
	const margin = Number(document.match(/<w:pgMar[^>]*w:right="(\d+)"/)?.[1]);
	expect((size - margin) / 20).toBeGreaterThanOrEqual(right);
	const settings = await zip.file('word/settings.xml')!.async('string');
	expect(settings).toMatch(/w:name="compatibilityMode"[^>]*w:val="14"/);
});

it.each([
	['614-clause-numbers-from-4', ['4.', '4.1', '4.2', '4.2.1', '4.2.2', '4.3']],
	['614-clause-numbers-gap', ['1.', '1.1', '1.2', '1.4', '1.5', '1.5.1', '1.5.3']],
] as const)('keeps every displayed marker in %s (#614)', async (name, labels) => {
	const { model } = await convert(name);
	expect([...computeListLabels(model).values()].map(({ text }) => text)).toEqual(labels);
});

it('rebuilds the numbered columns in reading order and joins the clause across them (#615)', async () => {
	const control = await convert('615-clauses-one-column');
	const { document, model, paragraphs } = await convert('615-clauses-two-columns');
	expect(model.sections?.map((section) => section.columns.count)).toEqual([1, 2, 1]);
	expect(document).not.toContain('<w:br w:type="column"/>');
	const labels = computeListLabels(model);
	expect([...labels.values()].map(({ text }) => text)).toEqual(
		[...computeListLabels(control.model).values()].map(({ text }) => text),
	);
	const crossing = paragraphs.find((paragraph) => labels.get(paragraph.id)?.text === '1.2.3');
	expect(crossing?.text).toMatch(
		/^The third item concerned.*so that nothing would be answered twice\.$/,
	);
	expect(paragraphs.at(-1)?.text).toMatch(/^The meeting ended with a summary/);
});

it.each(['616-header-page-number-only', '616-header-picture-page-number'])(
	'keeps the PAGE field in the header of %s (#616)',
	async (name) => {
		const { document, zip, paragraphs } = await convert(name);
		const header = await zip.file('word/header1.xml')!.async('string');
		expect(header).toContain('> PAGE </w:instrText>');
		expect(header).toContain('w:jc w:val="right"');
		if (name.includes('picture')) expect(header).toContain('wp:anchor');
		expect(document).not.toContain('> PAGE </w:instrText>');
		expect(paragraphs.some(({ text }) => /^(?:[1-3]\s)|next 2 quarter/.test(text))).toBe(false);
	},
);

it('uses single spacing for the five embedded font faces (#617)', async () => {
	const { paragraphs, document } = await convert('617-line-pitch-fonts');
	expect(paragraphs).toHaveLength(10);
	expect(document).not.toMatch(/<w:spacing[^>]+w:line=/);
});

it.each([
	['618-box-two-paragraphs', ['ANNEX 1', 'GENERAL TERMS OF THE REVIEW'], 0],
	[
		'618-boxed-shaded-block',
		['Sample Company', 'Advisers', '1 Example Street - Exampletown', 'Open from Monday to Friday'],
		4,
	],
] as const)(
	'keeps the boxed text in editable paragraphs in %s (#618)',
	async (name, texts, shaded) => {
		const { document, paragraphs } = await convert(name);
		expect(
			paragraphs
				.filter(({ text }) => texts.some((entry) => entry === text))
				.map(({ text }) => text),
		).toEqual(texts);
		expect(document.match(/<w:pBdr>/g)).toHaveLength(texts.length);
		expect(document.match(/w:fill="E7E6E6"/g) ?? []).toHaveLength(shaded);
		expect(document).not.toMatch(/wps:txbx|wp:anchor/);
	},
);

it('keeps all eight narrow paragraphs whole and justified (#619)', async () => {
	const { document, model, paragraphs } = await convert('619-narrow-justified');
	expect(model.sections?.map((section) => section.columns.count)).toEqual([1, 2, 1]);
	expect(model.blocks.some((block) => block.type === 'table')).toBe(false);
	const columns = paragraphs.slice(1, -1);
	expect(columns).toHaveLength(8);
	expect(columns.slice(0, 4).map(({ text }) => text)).toEqual(
		columns.slice(4).map(({ text }) => text),
	);
	expect(columns[2]?.text).toMatch(
		/^The subcontractors.*unquestionable professionalism.*programme\.$/,
	);
	expect(document.match(/<w:jc w:val="both"\/>/g)).toHaveLength(8);
	expect(document).not.toContain('<w:tab/>');
});

it('keeps bold on the clause label when it becomes editable numbering (#620)', async () => {
	const { document } = await convert('620-clause-numbers');
	const headingParagraph = document
		.match(/<w:p>[\s\S]*?<\/w:p>/g)
		?.find((paragraph) => paragraph.includes('Conduct of the review'));
	expect(headingParagraph).toMatch(/<w:numPr>.*?<w:rPr><w:b\/>.*?<\/w:rPr><\/w:pPr>/);
});

it('keeps white-shaded text in the body like the unshaded control (#627)', async () => {
	const control = await convert('627-no-shading');
	const shaded = await convert('627-white-shading');
	expect(shaded.paragraphs.map(({ align }) => align)).toEqual(
		control.paragraphs.map(({ align }) => align),
	);
	expect(shaded.paragraphs).toHaveLength(10);
	expect(shaded.paragraphs[0]?.text).toBe('IMPORTANT NOTICE');
	expect(
		shaded.paragraphs.flatMap(({ text }) =>
			[...text.matchAll(/\(item (\d+)\)/g)].map((match) => Number(match[1])),
		),
	).toEqual(Array.from({ length: 63 }, (_, index) => 122 + index));
	expect(shaded.document).not.toMatch(/wps:txbx|wp:anchor/);
});

it('keeps a white fill where it covers another drawing (#627)', async () => {
	const source = simplePdf('0 0 1 rg 72 620 120 60 re f 1 g 100 640 30 20 re f');
	const { docx } = await convertPdf(source);
	const zip = await JSZip.loadAsync(docx);
	const document = await zip.file('word/document.xml')!.async('string');
	expect(document).toContain('<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>');
});

it('measures ruled cell padding from the aligned edge of the contents (#628)', async () => {
	const { model } = await convert('628-table-amounts');
	const table = model.blocks.find((block) => block.type === 'table');
	expect(table?.cellMargins?.left).toBeLessThanOrEqual(108);
	expect(table?.cellMargins?.right).toBeLessThanOrEqual(108);
	expect(table?.rows).toHaveLength(4);
	expect(
		table?.rows
			.flat()
			.flatMap((cell) => cell.paragraphs)
			.map((paragraph) => paragraph.runs.map((run) => run.text).join('')),
	).toContain('-165.00 EUR');
});

it('starts the wider column independently and makes room for the narrow column text (#629)', async () => {
	const { document, model, paragraphs } = await convert('629-side-column');
	const columns = model.sections?.[0]?.columns;
	expect(columns).toMatchObject({ count: 2, equalWidth: false });
	expect(columns?.widths?.[0]?.widthTwips).toBeGreaterThanOrEqual(79.7 * 20);
	expect(document.match(/<w:br w:type="column"\/>/g)).toHaveLength(1);
	const date = document
		.match(/<w:p>[\s\S]*?<\/w:p>/g)
		?.find((paragraph) => paragraph.includes('Exampletown, 3 March 2025'));
	expect(date).toMatch(/<w:br w:type="column"\/>[\s\S]*?Exampletown, 3 March 2025/);
	const longest = paragraphs.find(({ text }) => text === 'Diploma in records management');
	expect(longest?.runs[0]?.fontSize).toBe(6);
	expect(longest?.runs[0]?.verticalAlign).toBeUndefined();
});

it('keeps the header logo beside five separate right-aligned lines (#649)', async () => {
	const { document, model, paragraphs } = await convert('649-header-table-logo-address');
	const first = model.blocks[0];
	const image =
		first?.type === 'paragraph' ? first.runs.find((run) => run.image)?.image : undefined;
	expect(image?.anchored).toBe(true);
	expect(image?.widthPx).toBeCloseTo((113.35 * 96) / 72, 1);
	const anchor = document.match(/<wp:anchor[\s\S]*?<\/wp:anchor>/)?.[0];
	for (const [axis, points] of [
		['H', 71.35],
		['V', 35.4],
	] as const) {
		const offset = anchor?.match(
			new RegExp(`<wp:position${axis} relativeFrom="page"><wp:posOffset>(\\d+)<`),
		)?.[1];
		expect(Number(offset) / 12700).toBeCloseTo(points, 1);
	}
	expect(paragraphs.slice(0, 5).map(({ text, align }) => [text, align])).toEqual([
		['Jane Doe', 'right'],
		['Adviser', 'right'],
		['Senior partner, public affairs', 'right'],
		['1 Example Street - Exampletown', 'right'],
		['Phone 00 00 00 00 00', 'right'],
	]);
	expect(paragraphs[5]?.text).toBe('Recipient block');
});
