import { readFile } from 'node:fs/promises';
import JSZip from 'jszip';
import { expect, it } from 'vitest';
import { loadDocx } from '../parse';
import { computeListLabels } from '../numbering-format';
import { convertPdf } from './index';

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
	const { model, paragraphs } = await convert('615-clauses-two-columns');
	expect(model.sections?.map((section) => section.columns.count)).toEqual([1, 2, 1]);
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
