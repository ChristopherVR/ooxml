// @vitest-environment node
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { decodePng } from '../../drawingml/raster-decode';
import { openPdf, type PdfPageContent } from '../../pdf/index';
import { loadDocx } from '../index';
import { pageLines } from '../pdf-import/lines';
import { referenceFonts } from './__fixtures__/word-reference/reference';
import { exportDocxPdf } from './index';

const fonts = referenceFonts();
const fixture = (name: string) =>
	loadDocx(readFileSync(new URL(`./__fixtures__/libreoffice/${name}.docx`, import.meta.url)));

async function exportFixture(name: string) {
	const { model, media } = await fixture(name);
	const { bytes, report } = await exportDocxPdf(model, { ...(media ? { media } : {}), fonts });
	return { pdf: await openPdf(bytes), report, media };
}

const linesOf = (page: PdfPageContent) =>
	pageLines(page.index, page.spans).lines.map((line) => ({ ...line, text: line.text.trimEnd() }));
const compact = (text: string) => text.replace(/\s+/gu, '');

describe('Word PDF export with LibreOffice regression fixtures', () => {
	it('keeps split-column body text above the physical footer (shape-anchored-in-follow)', async () => {
		const { pdf } = await exportFixture('shape-anchored-in-follow');
		expect(pdf.pageCount).toBe(3);
		const first = await pdf.page(0);
		const body = first.spans.filter((span) => !span.artifact && span.text.trim());
		const footer = first.spans.filter((span) => span.artifact && span.y > first.height / 2);
		expect(footer.length).toBeGreaterThan(0);
		expect(Math.max(...body.map((span) => span.y))).toBeLessThan(
			Math.min(...footer.map((span) => span.y)),
		);
		const second = await pdf.page(1);
		const rightColumnText = second.spans
			.filter((span) => span.x > second.width / 2)
			.map((span) => span.text)
			.join(' ');
		expect(rightColumnText).toMatch(/Shape:\s+Rectangle/u);
		const landscape = await pdf.page(2);
		expect(landscape.width).toBeGreaterThan(landscape.height);
		expect(landscape.spans).toEqual([]);
	});

	it('draws the automatic title of a multi-series chart (Chart_BorderLine_Style)', async () => {
		const { pdf } = await exportFixture('Chart_BorderLine_Style');
		expect(linesOf(await pdf.page(0)).map((line) => line.text)).toContain('Chart Title');
	});

	it('keeps a long outside pie label inside its PDF frame (outside_long_data_label)', async () => {
		const { pdf } = await exportFixture('outside_long_data_label');
		const { spans, paths } = await pdf.page(0);
		const text = compact(spans.map((span) => span.text).join(''));
		expect(text).toContain('reallyreallylongdatalabel1madeevenlonger');
		expect(text).toContain('datalabel2');
		const pie = paths?.filter(({ fill }) => fill === '#4472c4' || fill === '#ed7d31') ?? [];
		expect(pie).toHaveLength(2);
		const rim = Math.max(...pie.map(({ x1 }) => x1));
		const outside = spans.filter(({ x, width }) => x + width / 2 > rim);
		expect(compact(outside.map(({ text }) => text).join(''))).toBe(
			'reallyreallylongdatalabel1madeevenlonger',
		);
		expect(new Set(outside.map(({ y }) => Math.round(y))).size).toBeGreaterThan(1);
	});

	it('keeps the authored chart axis title as selectable text in PDF (tdf134676)', async () => {
		const { pdf, report } = await exportFixture('tdf134676');
		expect(pdf.pageCount).toBe(1);
		expect(report.omitted).toEqual([]);
		const lines = linesOf(await pdf.page(0)).map((line) => line.text);
		expect(lines).toContain(
			'In Word the default length of the axis title box is about to 80% of the length of the',
		);
		expect(lines).toContain('chart area.');
	});

	it('paginates a merged cell with bottom-to-top text across two pages (tdf127118)', async () => {
		const { pdf } = await exportFixture('tdf127118');
		expect(pdf.pageCount).toBe(2);
		const first = await pdf.page(0);
		const body = first.spans.filter((span) => Math.abs(span.angle) > 1);
		expect(compact(body.map((span) => span.text).join(''))).toContain(
			'Loremconsecteturadipiscingelit.Vestibulumconsequatmiqufdfdispretiumsemper.',
		);
		expect(linesOf(first).map((line) => line.text)).toEqual(['1.', '2.']);
		expect(linesOf(await pdf.page(1)).map((line) => line.text)).toEqual(['3.']);
	});

	it('keeps text visible when automatic paragraph spacing starts an exact-height row (tdf117982)', async () => {
		const { pdf } = await exportFixture('tdf117982');
		expect(pdf.pageCount).toBe(1);
		const page = await pdf.page(0);
		const right = pageLines(
			page.index,
			page.spans.filter((span) => span.x > 200),
		).lines.filter((line) => line.text.startsWith('18pt row height'));
		expect(right.map((line) => line.text.trimEnd())).toEqual([
			'18pt row height + 20 pt below paragraph',
			'18pt row height + 20 pt above paragraph',
			'18pt row height + 20 pt below paragraph + 20 pt above',
		]);
		// Word's baselines in the three 17 pt rows. LibreOffice agrees within 0.4 pt.
		expect(right.map((line) => Math.round(line.baseline))).toEqual([82, 99, 116]);
	});

	it.each(['tdf115719', 'tdf115719b', 'tdf123243'])(
		'keeps both text boxes visible on the expected page in %s (#521, #621)',
		async (name) => {
			const { pdf } = await exportFixture(name);
			expect(pdf.pageCount).toBe(2);
			const first = await pdf.page(0);
			expect(linesOf(first).map(({ text }) => compact(text))).toContain('Firstpara.');
			expect(first.spans.map(({ text }) => text).join('')).not.toContain('TextBox');
			const page = await pdf.page(1);
			const lines = linesOf(page);
			const text = compact(lines.map((line) => line.text).join(' '));
			for (const side of ['Left', 'Right']) {
				expect(text).toContain(`${side}TextBox,start.`);
				expect(text).toContain(`${side}TextBox,end.`);
			}
			expect(Math.max(...lines.map(({ bottom }) => bottom))).toBeLessThanOrEqual(page.height);
		},
	);

	it('keeps all rows of the table in a wrapping text box within the body area (#622)', async () => {
		const { pdf } = await exportFixture('tdf137655');
		expect(pdf.pageCount).toBe(2);
		const continuation = await pdf.page(1);
		const header = linesOf(continuation).findIndex(({ text }) => text === 'aaaaaaa');
		expect(header).toBeGreaterThanOrEqual(0);
		const rows = linesOf(continuation).slice(header + 1, header + 20);
		expect(rows.map(({ text }) => compact(text))).toEqual(
			Array.from({ length: 19 }, (_, index) => String(index + 1)),
		);
		// The A4 body ends at 785.2 pt. The footer page number is below this boundary.
		expect(rows.at(-1)?.bottom).toBeLessThan(785.2);
	});

	it('starts the floated table on the deleted anchor page (#623)', async () => {
		const { pdf } = await exportFixture('floattable-deleted-anchor');
		expect(pdf.pageCount).toBe(3);
		const first = await pdf.page(0);
		const last = await pdf.page(2);
		expect(linesOf(first).map(({ text }) => text)).toContain('Talking Points');
		expect(compact(last.spans.map(({ text }) => text).join(' '))).toContain(
			'Lynccontactlistforquickcalling.',
		);
	});

	it('keeps long floating table content flowing through all six pages (#623)', async () => {
		const { pdf } = await exportFixture('floattable-avoid-manip-ofst');
		expect(pdf.pageCount).toBe(6);
		const pages = await Promise.all(Array.from({ length: pdf.pageCount }, (_, i) => pdf.page(i)));
		const body = pages.map((page) => linesOf(page).filter(({ text }) => text.trim()));
		for (const lines of body) {
			expect(lines.length).toBeGreaterThan(15);
			expect(lines.at(-1)?.baseline).toBeLessThan(720);
		}
		const text = compact(body.flatMap((lines) => lines.map((line) => line.text)).join(' '));
		for (let number = 1; number <= 6; number++) expect(text).toContain(`Page${number}:`);
		expect(text).toContain('Xxxxxxxx/Xxxxxxxx´Xxxxxxxx,Xxx-XxxxXxxxxxxxxxxxxxXxxxxxxx.');
	});

	it('starts a split floating table on the same page as its keep-with-next paragraph (#624)', async () => {
		const { pdf } = await exportFixture('tdf170620');
		expect(pdf.pageCount).toBe(2);
		const first = linesOf(await pdf.page(0));
		const second = linesOf(await pdf.page(1));
		expect(first.map(({ text }) => compact(text))).toContain('Keep-with-nextparagraph');
		expect(first.map(({ text }) => text)).toContain('Inner table A1');
		const rowNumbers = [...first, ...second].flatMap(
			({ text }) => /^Inner table A(\d+)$/u.exec(text)?.[1] ?? [],
		);
		expect(rowNumbers).toEqual(Array.from({ length: 56 }, (_, index) => String(index + 1)));
		expect(second.at(-1)?.text).toBe('Inner table A56');
	});

	it.each([
		['testWPGtextboxes', ['image1.png'], ['39×29']],
		['WPGbodyPr', ['image1.png'], ['865×613']],
		['fdo76591', ['image1.emf', 'image2.emf', 'image3.png'], []],
		['tdf48658_transparentOLEheader', ['image1.jpeg'], []],
	] as const)('loads and draws pictures in %s (#625)', async (name, files, dimensions) => {
		const { pdf, report, media } = await exportFixture(name);
		expect([...(media?.keys() ?? [])].sort()).toEqual(files.map((file) => `word/media/${file}`));
		expect(report.omitted).toEqual([]);
		const { images } = await pdf.page(0, { images: true });
		expect(images).toHaveLength(files.length);
		expect(images.every((image) => image.data?.length && image.width > 0 && image.height > 0)).toBe(
			true,
		);
		for (const extent of dimensions)
			expect(images.map(({ pixelWidth, pixelHeight }) => `${pixelWidth}×${pixelHeight}`)).toContain(
				extent,
			);
		if (name === 'tdf48658_transparentOLEheader')
			expect(images[0]).toMatchObject({ format: 'jpeg', y: expect.any(Number) });
	});

	it('paints the OLE preview with a raster sized for its print box (#626)', async () => {
		const { pdf, report } = await exportFixture('tdf95777');
		expect(report.omitted).toEqual([]);
		const { images } = await pdf.page(0, { images: true });
		expect(images).toHaveLength(1);
		const image = images[0];
		expect(image).toMatchObject({
			width: 358.5,
			height: 269.25,
			pixelWidth: 478,
			pixelHeight: 359,
		});
		const raster = image?.data && decodePng(image.data);
		expect(
			raster?.rgb.some(
				(value, index) => value < 100 && (raster.alpha?.[Math.floor(index / 3)] ?? 255) > 0,
			),
		).toBe(true);
	});
});
