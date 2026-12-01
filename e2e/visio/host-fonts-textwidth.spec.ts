import { expect, test, type Locator, type Page } from '@playwright/test';
import JSZip from 'jszip';
import { readFile } from 'node:fs/promises';
import type { VisioViewerElement } from 'ooxml-ui/visio';
import { createVsdxFixture } from './fixture.mjs';
import { openDemo } from './demo-page';

// #446: the host's `fonts` reach the edit worker, so a shape sized by TEXTWIDTH takes the width
// of its text in the face the page draws it with (bytes are registered in the worker, a
// `FontFace` is measured by the page).
const NS = 'http://schemas.microsoft.com/office/visio/2012/main';
const FAMILY = 'Host Fixture Serif';
const FOX = 'The quick brown fox jumps over the lazy dog';
/**
 * Greek and Cyrillic, outside the characters the page measures up front, with a combining acute
 * (one code point the subset covers outside them too); saved in the drawing, not typed.
 */
const GREEK = 'Ωμεγα Αλφα Привет мир Жук e\u0301';
const fontFile = (
	file = '../../src/core/docx/pdf-export/__fixtures__/fonts/NotoSerif-Regular.subset.ttf',
) => readFile(new URL(file, import.meta.url));
/** Noto Serif with Greek, Cyrillic and U+0301 (fixtures/README.md). */
const GREEK_FONT = './fixtures/fonts/NotoSerif-GreekCyrillic.subset.ttf';
const inch = (name: string, value: number, formula = '') =>
	`<Cell N="${name}" V="${value}" U="IN"${formula ? ` F="${formula}"` : ''}/>`;
const point = (name: string, points: number) => `<Cell N="${name}" V="${points / 72}" U="PT"/>`;
/** Noto Naskh Arabic with the Arabic letters (fixtures/README.md). */
const ARABIC_FONT = './fixtures/fonts/NotoNaskhArabic-Arabic.subset.ttf';
/** Arabic "salam" (joined letters) and lam-alef twice (the lam-alef ligature). */
const SALAM = 'سلام';
const LAM_ALEF = 'لالا';

/** A shape whose width is the width of its text, in the host's family at 12 pt, 4 pt margins. */
async function textWidthBox(text = 'Process', { rtl = false } = {}): Promise<number[]> {
	const zip = await JSZip.loadAsync(await createVsdxFixture('unused'));
	zip.file(
		'visio/pages/page1.xml',
		`<PageContents xmlns="${NS}"><Shapes><Shape ID="1" Type="Shape">${inch('PinX', 4)}${inch('PinY', 7)}${inch('Width', 1, 'GUARD(TEXTWIDTH(TheText))')}${inch('Height', 0.5)}${inch('LocPinX', 0.5, 'Width*0.5')}${inch('LocPinY', 0.25, 'Height*0.5')}${['LeftMargin', 'RightMargin', 'TopMargin', 'BottomMargin'].map((name) => point(name, 4)).join('')}<Section N="Character"><Row IX="0"><Cell N="Font" V="${FAMILY}"/>${point('Size', 12)}<Cell N="Style" V="0"/></Row></Section><Section N="Geometry" IX="0"><Row T="RelMoveTo" IX="1"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row><Row T="RelLineTo" IX="2"><Cell N="X" V="1"/><Cell N="Y" V="0"/></Row><Row T="RelLineTo" IX="3"><Cell N="X" V="1"/><Cell N="Y" V="1"/></Row><Row T="RelLineTo" IX="4"><Cell N="X" V="0"/><Cell N="Y" V="1"/></Row><Row T="RelLineTo" IX="5"><Cell N="X" V="0"/><Cell N="Y" V="0"/></Row></Section>${rtl ? '<Section N="Paragraph"><Row IX="0"><Cell N="Flags" V="1"/></Row></Section>' : ''}<Text>${rtl ? '<pp IX="0"/>' : ''}${text}</Text></Shape></Shapes></PageContents>`,
	);
	return [...(await zip.generateAsync({ type: 'uint8array' }))];
}

type Fonts = 'none' | 'bytes' | 'face';
/** Typing `text` into the shape, or setting its text to `size` pt. */
type Edit = { text: string } | { size: number };

/** Supplies the fonts, opens the drawing, edits the shape: its width in points. */
const widthAfterEdit = (
	viewer: Locator,
	drawing: number[],
	font: number[],
	fonts: Fonts,
	edit: Edit = { text: FOX },
) =>
	viewer.evaluate(
		async (node, [drawing, font, fonts, family, edit]) => {
			const element = node as VisioViewerElement;
			const data = new Uint8Array(font as number[]);
			if (fonts === 'bytes') element.fonts = [{ family: family as string, data }];
			else if (fonts === 'face') {
				const face = new FontFace(family as string, data);
				await face.load();
				element.fonts = [face];
			} else element.fonts = null;
			await element.load(new Uint8Array(drawing as number[]), 'text-width.vsdx');
			const page = element.controller.state.document!.pages[0]!;
			if ('text' in edit) await element.controller.replacePlainText(page.id, '1', edit.text);
			else
				await element.controller.applyEdits([
					{ type: 'format-text', pageId: page.id, shapeId: '1', fontSize: edit.size },
				]);
			return element.controller.state.document!.pages[0]!.shapes[0]!.width * 72;
		},
		[drawing, font, fonts, FAMILY, edit] as const,
	);

/**
 * `text` in the host face at `size` pt, measured on the page (pt) as Visio's TEXTWIDTH adds it up
 * (each code point's own advance, without kerning or ligatures), plus what TEXTWIDTH adds: the
 * margins and one space for the paragraph mark.
 */
const expectedWidth = (page: Page, text = FOX, size = 12) =>
	page.evaluate(
		([family, text, size]) => {
			const context = document.createElement('canvas').getContext('2d')!;
			context.font = `2048px "${family}"`;
			context.fontKerning = 'none';
			let width = 0;
			for (const char of `${text} `) width += context.measureText(char).width;
			return (width / 2048) * size + 8;
		},
		[FAMILY, text, size] as const,
	);

test('TEXTWIDTH measures with the host font file and with a host FontFace', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	const drawing = await textWidthBox();
	const font = [...(await fontFile())];

	// Without the file the worker cannot measure the family, so the saved width stays.
	const without = await widthAfterEdit(viewer, drawing, font, 'none');
	expect(without).toBeCloseTo(72, 3);

	const bytes = await widthAfterEdit(viewer, drawing, font, 'bytes');
	const expected = await expectedWidth(page);
	expect(expected).toBeGreaterThan(150);
	expect(bytes).toBeCloseTo(expected, 0);

	// A FontFace cannot reach the worker; the page measures it for the edit instead.
	const face = await widthAfterEdit(viewer, drawing, font, 'face');
	expect(Math.abs(face - bytes)).toBeLessThan(0.25);
	expect(errors).toEqual([]);
});

test('TEXTWIDTH measures saved text outside Latin in a host FontFace (#446)', async ({ page }) => {
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await openDemo(page);
	const viewer = page.locator('visio-viewer');
	// The edit carries none of the text: it sets the size, so the saved text is measured again.
	const drawing = await textWidthBox(GREEK);
	const font = [...(await fontFile(GREEK_FONT))];
	const edit = { size: 18 };

	expect(await widthAfterEdit(viewer, drawing, font, 'none', edit)).toBeCloseTo(72, 3);
	const bytes = await widthAfterEdit(viewer, drawing, font, 'bytes', edit);
	const expected = await expectedWidth(page, GREEK, 18);
	expect(expected).toBeGreaterThan(150);
	expect(bytes).toBeCloseTo(expected, 0);

	// The page measures the characters the worker asks for, and the worker runs the edit again.
	const face = await widthAfterEdit(viewer, drawing, font, 'face', edit);
	expect(Math.abs(face - bytes)).toBeLessThan(0.25);
	expect(errors).toEqual([]);
});

/**
 * Visio 16's own `TEXTWIDTH` (scripts/office/visio/record-visio-text-shaping.ps1), less the 8 pt margins this
 * drawing adds: Arabic in Noto Naskh Arabic at 100 pt, with zero margins, the same in a left-to-right
 * and a right-to-left paragraph. It equals the shaped width of the whole run plus one space for
 * the paragraph mark; the sum of the isolated letters' advances would be 233.5 pt and 166.6 pt
 * plus that space.
 */
const VISIO_ARABIC = [
	[SALAM, 197.804],
	[LAM_ALEF, 125.704],
] as const;

for (const rtl of [false, true]) {
	test(`TEXTWIDTH shapes Arabic as Visio does, in a ${rtl ? 'right-to-left' : 'left-to-right'} paragraph`, async ({
		page,
	}) => {
		const errors: string[] = [];
		page.on('pageerror', (error) => errors.push(error.message));
		await openDemo(page);
		const viewer = page.locator('visio-viewer');
		const font = [...(await fontFile(ARABIC_FONT))];
		for (const [text, visio] of VISIO_ARABIC) {
			const drawing = await textWidthBox(text, { rtl });
			const edit = { size: 100 };
			const args = [viewer, drawing, font] as const;
			// The family is the fixture's own name, so only the file can measure it.
			expect(await widthAfterEdit(...args, 'none', edit)).toBeCloseTo(72, 3);
			const bytes = await widthAfterEdit(...args, 'bytes', edit);
			// Within 0.25 pt at 100 pt: Linux Chromium's shaped widths differ from Windows' by ~0.07 pt.
			expect(Math.abs(bytes - (visio + 8))).toBeLessThan(0.25);
			// A FontFace: the page measures the run the worker asks for.
			const face = await widthAfterEdit(...args, 'face', edit);
			expect(Math.abs(face - bytes)).toBeLessThan(0.25);
		}
		expect(errors).toEqual([]);
	});
}
