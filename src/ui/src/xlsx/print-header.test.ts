import { readFileSync } from 'node:fs';
import path from 'node:path';
import { expect, it } from 'vitest';
import { createEditSession, loadXlsx } from 'ooxml-core/xlsx';
import { buildPrintHtml } from './print-pages';
import { headerFooterImagesReady } from './header-image';
import { tiffTestPicture } from '../tiff-picture.fixtures';

const fixture = () =>
	new Uint8Array(
		readFileSync(
			path.join(
				import.meta.dirname,
				'..',
				'..',
				'..',
				'core',
				'xlsx',
				'__fixtures__',
				'excel-header-images.xlsx',
			),
		),
	);

it('prints header pictures, page-number offsets, theme colours and double underline', async () => {
	const wb = await loadXlsx(fixture());
	const html = buildPrintHtml(wb, 0, 'Book.xlsx');
	// Page 1 shows the first-page header, whose left section holds a picture.
	expect(html.match(/<img src="data:image\/png;base64,/g)).toHaveLength(1);
	expect(html).toContain('width:40px;height:20px');
	const edit = createEditSession(wb);
	edit.setPageSetup(0, {
		differentFirst: false,
		header: '&C&K05+000Page &P+2&E&Xx',
	});
	const next = buildPrintHtml(wb, 0, 'Book.xlsx');
	expect(next).toContain('Page 3');
	expect(next).toMatch(/color:#[0-9A-F]{6}/);
	expect(next).toContain('text-decoration-style:double');
	expect(next).toContain('vertical-align:super');
});

it('prints a TIFF header picture from a PNG of it once that is ready', async () => {
	const wb = await loadXlsx(fixture());
	const images = Object.values(wb.sheets[0]!.headerFooterImages ?? {});
	expect(images.length).toBeGreaterThan(0);
	for (const image of images) {
		wb.source!.parts.set(image!.partName, tiffTestPicture());
		image!.contentType = 'image/tiff';
	}
	// Built before the PNG is ready, the page leaves the picture out rather than show a TIFF.
	expect(buildPrintHtml(wb, 0, 'Book.xlsx')).not.toContain('<img');
	expect(await headerFooterImagesReady(wb, 0)).toBe(true);
	const html = buildPrintHtml(wb, 0, 'Book.xlsx');
	expect(html.match(/<img src="data:image\/png;base64,iVBORw0KGgo/g)).toHaveLength(1);
	expect(html).not.toContain('data:image/tiff');
	// Ready now: nothing waits a second time.
	expect(await headerFooterImagesReady(wb, 0)).toBe(false);
});
