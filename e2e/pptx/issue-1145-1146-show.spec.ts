/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright spec, `test`/`expect` come from @playwright/test */
/**
 * Two slide-show reports, in every binding:
 *
 * - Issue #1146: PowerPoint's `S` pauses a show that advances on its timings, and the
 *   show toolbar has a Pause / Resume button while the slide on screen has one.
 * - Issue #1145: Morph moves layout shapes as well. The loaded deck keeps them apart
 *   from the slides, so a binding that plans the morph from `slide.elements` alone
 *   paints the arriving layout's shape at its final place from the first frame.
 *
 * The deck is `issue-132-gradient-fill.pptx`: its slides advance after 3 s and slides 1
 * and 2 use different layouts. Each of those layouts gets a badge, at opposite edges,
 * and slide 2 enters with a slow morph. Slide 1 loses its effects: they take 12.7 s, and
 * as in PowerPoint a timed slide stays until its effects are over.
 *
 * Run: bunx playwright test issue-1145-1146-show
 */
import { readFileSync, writeFileSync } from 'node:fs';

import { expect, test } from '@playwright/test';
import JSZip from 'jszip';

import { fixture } from './support/deck';
import {
	openDeckFile,
	SHOW_STAGE,
	shownSlideNumber,
	TRANSITION_OVERLAY,
	waitForShowOn,
} from './support/show';

const BADGE = 'LAYOUTBADGE';
const MORPH =
	'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:p159="http://schemas.microsoft.com/office/powerpoint/2015/09/main" Requires="p159"><p:transition spd="slow" xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" p14:dur="3000"><p159:morph option="byObject"/></p:transition></mc:Choice><mc:Fallback><p:transition spd="slow"><p:fade/></p:transition></mc:Fallback></mc:AlternateContent>';

const badge = (x: number): string =>
	`<p:sp><p:nvSpPr><p:cNvPr id="9001" name="!!badge"/><p:cNvSpPr/><p:nvPr userDrawn="1"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x}" y="3000000"/><a:ext cx="1800000" cy="600000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="C00000"/></a:solidFill></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1200"/><a:t>${BADGE}</a:t></a:r></a:p></p:txBody></p:sp>`;

async function showDeck(path: string): Promise<void> {
	const zip = await JSZip.loadAsync(readFileSync(fixture('issue-132-gradient-fill.pptx')));
	const edit = async (part: string, change: (xml: string) => string): Promise<void> => {
		const xml = await zip.file(part)!.async('string');
		const next = change(xml);
		expect(next, `${part} must change`).not.toBe(xml);
		zip.file(part, next);
	};
	const addBadge = (x: number) => (xml: string) =>
		xml.replace('</p:spTree>', `${badge(x)}</p:spTree>`);
	await edit('ppt/slideLayouts/slideLayout1.xml', addBadge(0));
	await edit('ppt/slideLayouts/slideLayout4.xml', addBadge(10_000_000));
	await edit('ppt/slides/slide1.xml', (xml) => xml.replace(/<p:timing>.*<\/p:timing>/su, ''));
	await edit('ppt/slides/slide2.xml', (xml) =>
		xml.replace(
			/<mc:AlternateContent(?:(?!<\/mc:AlternateContent>).)*<p:transition.*?<\/mc:AlternateContent>/su,
			MORPH,
		),
	);
	writeFileSync(path, await zip.generateAsync({ type: 'nodebuffer' }));
}

test('S pauses the timed show, and a layout shape glides through the morph', async ({
	page,
}, testInfo) => {
	test.setTimeout(120_000);
	const deck = testInfo.outputPath('show.pptx');
	await showDeck(deck);
	await openDeckFile(page, deck, 5);
	await page.locator('[aria-label="Go to slide 1"]').first().click();
	await page.keyboard.press('Shift+F5');
	await expect(page.locator(SHOW_STAGE).first()).toBeVisible();
	await page.keyboard.press('s');
	await waitForShowOn(page, 1);

	// Well past slide 1's 3 s timing.
	await page.waitForTimeout(5500);
	expect(await shownSlideNumber(page)).toBe(1);

	// The toolbar says so, and its button toggles the same state as the key.
	await page.mouse.move(300, 300);
	await page.mouse.move(320, 320);
	const button = page.locator('[data-pptx-present-control="auto-advance"]').first();
	await expect(button).toHaveAttribute('aria-label', 'Resume');

	const samples = await page.evaluateHandle(
		([stage, overlay, text]) => {
			const seen: number[] = [];
			const timer = setInterval(() => {
				const box = document.querySelector(stage)?.getBoundingClientRect();
				// A binding glides either the stage's own copy or one in the overlay over it.
				for (const node of document.querySelectorAll(
					`${stage} [data-element-id], ${overlay} [data-element-id]`,
				)) {
					if (box && node.textContent?.includes(text)) {
						seen.push((node.getBoundingClientRect().left - box.left) / box.width);
					}
				}
			}, 30);
			return { seen, stop: () => clearInterval(timer) };
		},
		[SHOW_STAGE, TRANSITION_OVERLAY, BADGE] as const,
	);
	await button.click();
	await waitForShowOn(page, 2);
	const seen = await samples.evaluate((handle) => {
		handle.stop();
		return handle.seen;
	});
	// From the left edge to 82% of the slide, through the middle rather than in one jump.
	expect(Math.min(...seen)).toBeLessThan(0.1);
	expect(Math.max(...seen)).toBeGreaterThan(0.75);
	expect(seen.filter((x) => x > 0.2 && x < 0.65).length).toBeGreaterThan(2);
	// Slide 2 has no timing here, so there is nothing to pause.
	await expect(page.locator('[data-pptx-present-control="auto-advance"]')).toHaveCount(0);
});
