/* oxlint-disable vitest/prefer-importing-vitest-globals -- Playwright owns test and expect */
/**
 * The presenter console in use, run identically against every framework demo: its timer counts and
 * obeys Pause and Reset (issue #1175), the touch buttons of the show stay away from it on a PC with
 * a touch screen (#1176), quick presses of Previous and Next select no text (#1178), and the keys of
 * the slide show work there. After the last slide comes the end of the show.
 */
import { expect, test } from '@playwright/test';
import type { Page } from '@playwright/test';

import { fixture, loadDeck } from './support/deck';
import { waitForShowSettled } from './support/show';

// A mouse and a touch screen: `any-pointer: coarse` matches, the layout stays the desktop one.
test.use({ viewport: { width: 1440, height: 900 }, hasTouch: true });

const control = (page: Page, id: string) =>
	page.locator(`[data-pptx-presenter-control="${id}"]`).first();

async function openPresenterView(page: Page): Promise<void> {
	await loadDeck(page, fixture('sample-deck.pptx'));
	await page
		.getByRole('button', { name: /^present$|slide show/iu })
		.first()
		.click({ force: true });
	await waitForShowSettled(page);
	await page.mouse.move(720, 860);
	await page.mouse.move(721, 858);
	const toggle = page.locator('[data-pptx-present-control="presenter-view"]').first();
	await toggle.waitFor();
	await waitForShowSettled(page);
	await toggle.click({ force: true });
	await control(page, 'timer-toggle').waitFor();
}

/** The console's elapsed reading in seconds: the clock beside the label "Elapsed". */
async function elapsedSeconds(page: Page): Promise<number> {
	return page.evaluate(() => {
		const label = [...document.querySelectorAll('*')].find(
			(node) => node.childElementCount === 0 && /^elapsed$/iu.test((node.textContent ?? '').trim()),
		);
		const reading = /(\d+):(\d\d)/u.exec(label?.parentElement?.textContent ?? '');
		return reading ? Number(reading[1]) * 60 + Number(reading[2]) : -1;
	});
}

test('the elapsed time counts, pauses, resumes and resets', async ({ page }) => {
	await openPresenterView(page);
	await expect.poll(() => elapsedSeconds(page)).toBeGreaterThanOrEqual(2);

	await control(page, 'timer-toggle').click();
	// The readout may still move to the second the press fell in.
	await page.waitForTimeout(1_100);
	const paused = await elapsedSeconds(page);
	await page.waitForTimeout(2_200);
	expect(await elapsedSeconds(page)).toBe(paused);

	await control(page, 'timer-toggle').click();
	await expect.poll(() => elapsedSeconds(page)).toBeGreaterThan(paused);
	// The time spent paused is not counted.
	expect(await elapsedSeconds(page)).toBeLessThanOrEqual(paused + 2);

	await expect.poll(() => elapsedSeconds(page)).toBeGreaterThanOrEqual(paused + 3);
	await control(page, 'timer-reset').click();
	await expect.poll(() => elapsedSeconds(page), { intervals: [100] }).toBeLessThanOrEqual(1);
});

test('the touch buttons of the show stay away from the console', async ({ page }) => {
	await openPresenterView(page);
	expect(await page.evaluate(() => matchMedia('(any-pointer: coarse)').matches)).toBe(true);
	const covering = await page.evaluate(() => {
		const { innerWidth: width, innerHeight: height } = window;
		const spots: [string, number, number][] = [
			['top right', width - 30, 30],
			['left edge', 30, height / 2],
			['right edge', width - 30, height / 2],
		];
		return spots
			.filter(([, x, y]) => {
				const button = document.elementFromPoint(x, y)?.closest('button');
				return button && getComputedStyle(button).position === 'fixed';
			})
			.map(([name]) => name);
	});
	expect(covering).toEqual([]);
});

test('quick presses of Previous and Next select no text', async ({ page }) => {
	await openPresenterView(page);
	for (const id of ['next', 'prev', 'prev']) {
		await control(page, id).dblclick({ force: true });
		expect(await page.evaluate(() => getSelection()?.type), id).not.toBe('Range');
	}
});

test('the toolbar of the show stays away from the console', async ({ page }) => {
	await openPresenterView(page);
	await page.mouse.move(720, 700);
	await page.mouse.move(724, 860);
	await page.waitForTimeout(500);
	const isCovered = await page.evaluate(() => {
		const bar = document.querySelector('pptx-ui-present-toolbar')?.getBoundingClientRect();
		const top = bar && document.elementFromPoint(bar.x + bar.width / 2, bar.y + bar.height / 2);
		return top?.tagName.toLowerCase() === 'pptx-ui-present-toolbar';
	});
	expect(isCovered).toBe(false);
});

test('the keys of the slide show work in the console', async ({ page }) => {
	await openPresenterView(page);
	const press = async (key: string, id: string, isOn: boolean): Promise<void> => {
		await page.keyboard.press(key);
		await expect(control(page, id), `${key}: ${id}`).toHaveAttribute('aria-pressed', String(isOn));
	};
	// The slide keeps its size on the way to the next one and back.
	const title = page.locator('[data-pptx-presenter-slide]').first().getByText('Atlas').first();
	const width = async (): Promise<number> => (await title.boundingBox())?.width ?? 0;
	const before = await width();
	expect(before).toBeGreaterThan(0);
	for (const key of ['ArrowRight', 'ArrowLeft']) {
		await page.keyboard.press(key);
		await page.waitForTimeout(600);
	}
	expect(await width()).toBeCloseTo(before, 0);
	await press('b', 'blackout-black', true);
	await press('w', 'blackout-white', true);
	await press('w', 'blackout-white', false);
	await press('Control+p', 'pen', true);
	await press('Control+l', 'laser', true);
	await press('Control+a', 'laser', false);
	await page.keyboard.press('Escape');
	await expect(control(page, 'timer-toggle')).toHaveCount(0);
});

test('Enter and Space press the button that Tab moved to, and go on after a click', async ({
	page,
}) => {
	await openPresenterView(page);
	const pen = control(page, 'pen');
	await pen.click();
	await expect(pen).toHaveAttribute('aria-pressed', 'true');
	await page.keyboard.press('Shift+Tab');
	await page.keyboard.press('Tab');
	await expect(pen).toBeFocused();
	await page.keyboard.press('Space');
	await expect(pen).toHaveAttribute('aria-pressed', 'false');
	await page.keyboard.press('Enter');
	await expect(pen).toHaveAttribute('aria-pressed', 'true');
	await pen.click();
	await expect(pen).toHaveAttribute('aria-pressed', 'false');
	await control(page, 'laser').click();
	await page.keyboard.press('Space');
	await expect(control(page, 'laser')).toHaveAttribute('aria-pressed', 'true');
});

test('the keys go on after the list of all slides, which Escape closes first', async ({ page }) => {
	await openPresenterView(page);
	const list = page.locator('[data-pptx-presenter-navigator]').first();
	const position = (index: number) =>
		expect(page.getByText(new RegExp(`slide\\s*${index} (?:/|of) 7`, 'iu')).first()).toBeVisible();
	await control(page, 'all-slides').click();
	await list.getByRole('button').nth(3).click();
	await expect(list).toBeHidden();
	await position(3);
	await page.keyboard.press('ArrowRight');
	await position(4);
	await page.keyboard.press('Control+s');
	await expect(list).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(list).toBeHidden();
	await expect(control(page, 'timer-toggle')).toBeVisible();
	await page.keyboard.press('Escape');
	await expect(control(page, 'timer-toggle')).toHaveCount(0);
});

test('notes that can be written in the console get the keys', async ({ page }) => {
	await openPresenterView(page);
	const field = page.locator('[data-pptx-presenter-notes] textarea').first();
	test.skip((await field.count()) === 0, 'This binding shows the notes as text.');
	await field.fill('');
	await field.pressSequentially('be back at 3');
	await expect(field).toHaveValue('be back at 3');
	await expect(control(page, 'blackout-black')).toHaveAttribute('aria-pressed', 'false');
	await page.keyboard.press('Escape');
	await expect(field).not.toBeFocused();
	await expect(control(page, 'timer-toggle')).toBeVisible();
	await expect(field).toHaveValue('be back at 3');
});

test('the end of the show follows the last slide, and Next ends the show', async ({ page }) => {
	await openPresenterView(page);
	// The show under the console may have its own.
	const end = page.locator('[data-pptx-end-of-show]:visible').first();
	const next = control(page, 'next');
	const toTheEnd = async () => {
		// The last slide may have effects to play first.
		await expect(async () => {
			// A press too many would end the show.
			if (!(await end.isVisible())) await next.click();
			await expect(end).toBeVisible({ timeout: 1_000 });
		}).toPass();
	};
	await page.keyboard.press('End');
	await toTheEnd();
	await page.keyboard.press('ArrowLeft');
	await expect(end).toHaveCount(0);
	await expect(next).toBeVisible();
	await toTheEnd();
	await page.keyboard.press('ArrowRight');
	await expect(control(page, 'timer-toggle')).toHaveCount(0);
});
