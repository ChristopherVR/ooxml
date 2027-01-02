import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { expect, it } from 'vitest';
import { parseVsdx, type VisioDocument, type VisioShape } from 'ooxml-core/visio';
import { demoDocument } from 'ooxml-core/visio/ui';
import { exportPageSvg } from './export-svg';
import { createPrintSnapshot } from './print-snapshot';
import { renderPage, type RenderOptions } from './render-svg';
import { convertVisioMetafile } from './worker-metafile';

const XLINK = 'http://www.w3.org/1999/xlink';
/** A metafile of 720 by 720 units: one unit is a tenth of a point at an inch. */
const picture = (...widths: number[]) =>
	new TextEncoder().encode(
		`<svg xmlns="http://www.w3.org/2000/svg" width="720" height="720" viewBox="0 0 720 720" preserveAspectRatio="none">${widths
			.map(
				(width) =>
					`<path d="M0 0L9 9" fill="none" stroke="#000000" stroke-width="${width}"></path>`,
			)
			.join('')}</svg>`,
	);

function drawing(bytes: Uint8Array, ...sizes: [number, number][]): VisioDocument {
	const document = structuredClone(demoDocument);
	const page = document.pages[0]!;
	const [shape] = page.shapes;
	page.shapes = sizes.map(([width, height], index): VisioShape => ({
		...shape!,
		id: String(index + 1),
		width,
		height,
		children: [],
		geometry: [],
		image: {
			mimeType: 'image/svg+xml',
			sourceMimeType: 'image/x-emf',
			pixelWidth: 720,
			pixelHeight: 720,
			bytes,
		},
	}));
	document.pages = [page];
	return document;
}
/** The widths of the lines in each picture of the page, and which picture each shape shows. */
function lines(model: VisioDocument, options: RenderOptions = {}) {
	const { svg, dispose } = renderPage(model, model.pages[0]!, { static: true, ...options });
	const href = (node: Element) => node.getAttributeNS(XLINK, 'href')!;
	const shown = [...svg.querySelectorAll('use')].map((use) => {
		const source = svg.querySelector(`${href(use)} image`)!;
		const markup = atob(href(source).split('base64,')[1]!);
		return [...markup.matchAll(/stroke-width="([^"]*)"/g)].map((match) => Number(match[1]));
	});
	const copies = svg.querySelectorAll('symbol').length;
	dispose();
	return { shown, copies };
}

it('draws no line of a metafile thinner than a quarter of a point', () => {
	const model = drawing(picture(0.5, 2, 4), [1, 1], [0.5, 0.5], [2, 2]);
	// A quarter of a point is 2.5, 5 and 1.25 units at these sizes, written with two digits.
	expect(lines(model)).toEqual({
		shown: [
			[2.5, 2.5, 4],
			[5, 5, 5],
			[1.2, 2, 4],
		],
		copies: 3,
	});
});

it('keeps one picture for shapes of the same size, and for all where no line is too thin', () => {
	expect(lines(drawing(picture(0.5), [1, 1], [1, 1])).copies).toBe(1);
	const wide = lines(drawing(picture(6), [1, 1], [0.5, 0.5]));
	expect(wide).toEqual({ shown: [[6], [6]], copies: 1 });
});

it('takes another width, none, or the pixels of a picture of the page', () => {
	const model = drawing(picture(0.5), [1, 1]);
	expect(lines(model, { pictureLineWidth: 0.01 }).shown).toEqual([[7.2]]);
	expect(lines(model, { pictureLineWidth: 0 }).shown).toEqual([[0.5]]);
	expect(lines(model, { hairline: 1 / 96 }).shown).toEqual([[7.5]]);
	for (const pictureLineWidth of [-1, 2, Number.NaN, '1'])
		expect(() => exportPageSvg(model, 0, { pictureLineWidth } as never)).toThrow(
			'pictureLineWidth',
		);
});

/** A picture of this many bytes with a thin line, shown at many sizes. */
const large = (bytes: number, sizes: number) => {
	const line = picture(0.5).length - picture().length;
	return drawing(
		picture(...Array.from({ length: Math.ceil(bytes / line) }, () => 0.5)),
		...Array.from({ length: sizes }, (_, index): [number, number] => [
			0.3 + index * 0.02,
			0.3 + index * 0.02,
		]),
	);
};
const symbols = (svg: string) => svg.match(/<symbol/g)!.length;

it('writes a page whose metafile does not fit at every size as it is saved', () => {
	// Each copy takes its room: some fit, and none within the lower limit of a host.
	expect(symbols(exportPageSvg(large(300_000, 20), 0).svg)).toBeGreaterThan(10);
	const plain = exportPageSvg(large(300_000, 20), 0, { maxBytes: 2_000_000 });
	expect(symbols(plain.svg)).toBe(1);
	expect(plain.byteLength).toBeLessThan(2_000_000);
	const hairline = exportPageSvg(large(1_500_000, 40), 0, { hairline: 1 / 150 });
	expect(hairline.byteLength).toBeLessThan(16 * 1024 * 1024);
});

it('prints pages that fit without the copies of their metafiles', () => {
	const model = large(300_000, 20);
	const snapshot = createPrintSnapshot(model, {
		pageIndices: [0],
		limits: { maxPageBytes: 2_000_000, maxTotalBytes: 2_000_000 },
	});
	expect(snapshot.pages[0]!.byteLength).toBeLessThan(2_000_000);
});

it('holds only so many copies of a metafile for a page', () => {
	const copies = (bytes: number, sizes: number) => lines(large(bytes, sizes)).copies;
	expect(copies(10, 150)).toBeLessThanOrEqual(101);
	// Eight megabytes of copies, and the picture itself.
	expect(copies(1_500_000, 40)).toBeLessThanOrEqual(7);
});

it('keeps the joints of a wall visible at each size, in a drawing made with Visio', async () => {
	const file = resolve(process.cwd(), '../core/visio/__fixtures__/thin-picture-lines-native.vsdx');
	const model = await parseVsdx(new Uint8Array(readFileSync(file)), {
		metafileConverter: convertVisioMetafile,
	});
	// A quarter of a point in the units of the picture, 2.8, 1.8 and 1.2 inches wide.
	const widths = lines(model).shown.map((found) => [...new Set(found)]);
	expect(widths).toEqual([[2.5], [3.9], [5.9]]);
});
