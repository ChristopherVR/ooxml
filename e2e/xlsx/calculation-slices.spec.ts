// A recalculation of many slow formulas leaves the page usable: typing goes on, the status bar
// shows the progress, and saving waits for the final values.
import { expect, test } from '@playwright/test';
import { createEditSession, createWorkbook, getCell, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import {
	editor,
	goToCell,
	grid,
	landingFileInput,
	openLanding,
	pageErrors,
	statusBar,
} from './helpers';

const ROWS = 400;
const TERMS = 40_000;

/** Each formula adds A1 up `TERMS` times, some milliseconds of work. */
async function slowWorkbook(): Promise<Buffer> {
	const workbook = createWorkbook();
	const session = createEditSession(workbook, { recalc: false });
	session.setCellInput(0, 0, 0, '0');
	for (let row = 0; row < ROWS; row++)
		session.setCellInput(0, row, 1, `=SUMPRODUCT(SIGN(ROW($1:$${TERMS}))*($A$1+${row}))`);
	session.calculateNow({ full: true });
	return Buffer.from(await saveXlsx(workbook));
}

test('stays usable while slow formulas calculate and saves final values', async ({ page }) => {
	test.setTimeout(120_000);
	const errors = pageErrors(page);
	await openLanding(page);
	const input = await landingFileInput(page);
	await input.setInputFiles({
		name: 'slow.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: await slowWorkbook(),
	});
	await expect(grid(page)).toBeVisible();
	const first = grid(page)
		.getByRole('row')
		.filter({ has: page.getByRole('rowheader', { name: '1', exact: true }) })
		.locator('[role=gridcell][aria-colindex="2"]');
	const progress = statusBar(page).locator('[data-item="calculating"]');
	// The progress goes when the calculation ends, so look more often than an assertion on it would.
	const showsProgress = () =>
		expect
			.poll(async () => (await progress.allTextContents()).join(), {
				intervals: [50],
				timeout: 15_000,
			})
			.toMatch(/^Calculating: \d+%$/);
	await goToCell(page, 'A1');
	await expect(progress).toHaveCount(0);

	await grid(page).focus();
	await page.keyboard.type('1');
	await page.keyboard.press('Enter');
	await showsProgress();

	// The page answers meanwhile, and another edit joins the calculation.
	await page.keyboard.type('typed');
	await page.keyboard.press('Enter');
	await showsProgress();
	await expect(first).toHaveText(String(TERMS), { timeout: 30_000 });

	const bytes = await editor(page).evaluate(async (node) =>
		Array.from(await (node as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
	);
	await expect(progress).toHaveCount(0);
	const sheet = (await loadXlsx(Uint8Array.from(bytes))).sheets[0]!;
	expect(getCell(sheet, 1, 0)?.value).toBe('typed');
	expect(getCell(sheet, ROWS - 1, 1)?.value).toBe(TERMS * ROWS);

	// Undone and left to settle by itself.
	await page.keyboard.press('Control+Z');
	await page.keyboard.press('Control+Z');
	await showsProgress();
	await expect(progress).toHaveCount(0, { timeout: 60_000 });
	await expect(first).toHaveText('0');
	expect(errors).toEqual([]);
});
