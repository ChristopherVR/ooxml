import { expect, test } from '@playwright/test';
import { createEditSession, createWorkbook, pictureAnchorAt, saveXlsx } from 'ooxml-core/xlsx';
import { decodePng, encodePng } from 'ooxml-core/drawingml';
import { editor, FRAMEWORKS, openLanding, pageErrors } from './helpers';

// A blue top and orange bottom distinguish a reflection from an unflipped copy.
async function sheet() {
	const book = createWorkbook();
	const edit = createEditSession(book);
	const rgb = Uint8Array.from(
		{ length: 30000 },
		(_, i) => (i < 15000 ? [17, 104, 221] : [232, 72, 35])[i % 3]!,
	);
	const bytes = encodePng(100, 100, rgb);
	for (const [i, style] of [
		'doubleFrameBlack',
		'reflectedRoundedRectangle',
		'softEdgeRectangle',
		'softEdgeOval',
	].entries()) {
		const anchor = pictureAnchorAt(
			{ row: 2 + 8 * Math.floor(i / 2), col: 1 + 3 * (i % 2) },
			140,
			100,
		);
		edit.addImage(0, bytes, 'image/png', anchor, style);
		edit.formatDrawing(0, i, { kind: 'pictureStyle', style });
	}
	edit.groupDrawings(0, [2, 3], 'Soft edges');
	return Buffer.from(await saveXlsx(book));
}

for (const framework of FRAMEWORKS)
	test(`paints picture frame bands, shadows, reflection and grouped soft edges (${framework})`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await page.locator('#landing-file').setInputFiles({
			name: 'picture-styles.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: await sheet(),
		});
		const photos = editor(page).locator('.xg-obj');
		await expect(photos.locator('[data-picture-art] image')).toHaveCount(4);
		const box = (await photos.first().boundingBox())!;
		const second = (await photos.nth(1).boundingBox())!;
		const group = (await photos.nth(2).boundingBox())!;
		const right = Math.round(second.x - box.x);
		const lower = Math.round(group.y - box.y);
		const clip = {
			x: Math.round(box.x) - 25,
			y: Math.round(box.y),
			width: right + 170,
			height: lower + 102,
		};
		await expect(async () => {
			const { rgb, width } = decodePng(await page.screenshot({ clip }))!;
			const channel = (x: number, y: number, c = 0) => rgb[(y * width + x + 25) * 3 + c]!;
			// Excel's 24px double black frame has 14.4px and 4.8px bands outside the image.
			expect(channel(-16, 24)).toBeLessThan(10);
			expect(channel(-7, 24)).toBeGreaterThan(210);
			expect(channel(-2, 24)).toBeLessThan(10);
			expect(channel(1, 24, 2)).toBeLessThan(channel(50, 24, 2) - 20);
			// Orange near the fold, fading to the worksheet by 28% of the reflected height.
			expect(channel(right + 71, 104)).toBeGreaterThan(channel(right + 71, 104, 2) + 25);
			expect(channel(right + 71, 133, 2)).toBeGreaterThan(235);
			// Both group members fade to white at the edge. Only the oval loses its corner.
			expect(channel(1, lower + 25)).toBeGreaterThan(150);
			expect(channel(23, lower + 25)).toBeLessThan(35);
			expect(channel(right + 13, lower + 13)).toBeGreaterThan(180);
			expect(channel(right + 70, lower + 25)).toBeLessThan(35);
		}).toPass({ timeout: 5000 });
		expect(errors).toEqual([]);
	});
