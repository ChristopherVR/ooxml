import { expect, test, type Page } from '@playwright/test';
import {
	createEditSession,
	createWorkbook,
	internStyle,
	putCell,
	saveXlsx,
	styleAt,
} from 'ooxml-core/xlsx';
import { grid, goToCell, landingFileInput, openLanding, pageErrors } from './helpers';

// Text a Latin font has no glyphs for is drawn with fallback fonts, and a browser makes a line of
// `normal` height taller for each of them. The words then sat above the digits of the same row.
const WORDS = ['項目', '設計', 'テスト', '한국어', '合計 12'];
const ALIGNMENTS = ['bottom', 'center', 'top'] as const;

async function workbookBytes(): Promise<Buffer> {
	const workbook = createWorkbook();
	const sheet = workbook.sheets[0]!;
	const base = styleAt(workbook, 0);
	const font = { ...base.font, name: 'Calibri', size: 11 };
	let row = 0;
	for (const vertical of ALIGNMENTS)
		for (const wrapText of [false, true])
			for (const word of WORDS) {
				const styleId = internStyle(workbook, { ...base, font, alignment: { vertical, wrapText } });
				const lines = (text: string) => (wrapText ? `${text}\n${text}` : text);
				putCell(sheet, row, 0, { value: lines(word), styleId });
				putCell(sheet, row, 1, { value: lines('Hxg'), styleId });
				putCell(sheet, row, 2, {
					value: lines(`Hxg${word}`),
					styleId,
					...(wrapText
						? {}
						: { richText: [{ text: 'Hxg' }, { text: word, font: { bold: true } }] }),
				});
				if (wrapText || row % 2) sheet.rowInfo.set(row, { height: 36, customHeight: true });
				// The editor opens over D1 in the font of the other cells; an empty cell rounds its size.
				if (row === 0) putCell(sheet, row, 3, { value: 'Hxg', styleId });
				row++;
			}
	// Wide enough that only the line breaks above wrap.
	createEditSession(workbook).setColumnWidth(0, [2], 24);
	return Buffer.from(await saveXlsx(workbook));
}

/** Of each painted row: its cells' last baseline, and the height of their text. */
const measure = (page: Page) =>
	grid(page).evaluate((root) => {
		const rows = new Map<string, { text: string; baseline: number; height: number }[]>();
		for (const cell of root.querySelectorAll<HTMLElement>('.xg-c:not([hidden])')) {
			const text = cell.querySelector<HTMLElement>('.xg-tx');
			if (!text) continue;
			const top = cell.getBoundingClientRect().top;
			const height = text.getBoundingClientRect().height;
			// An empty inline block stands on the baseline of the last line.
			const mark = document.createElement('i');
			mark.style.display = 'inline-block';
			text.append(mark);
			const baseline = mark.getBoundingClientRect().bottom - top;
			mark.remove();
			const list = rows.get(cell.style.top) ?? [];
			list.push({ text: text.textContent ?? '', baseline, height });
			rows.set(cell.style.top, list);
		}
		return [...rows.values()];
	});

test('Japanese, Korean and Latin cells of a row share a baseline', async ({ page }) => {
	await page.setViewportSize({ width: 1280, height: 1400 });
	const errors = pageErrors(page);
	await openLanding(page);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'EastAsian.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: await workbookBytes(),
	});
	await expect(grid(page)).toContainText('項目');
	for (const zoom of [100, 130]) {
		await page.locator('xlsx-editor').evaluate((node, value) => {
			(node as unknown as { zoom: number }).zoom = value;
		}, zoom);
		await page.waitForTimeout(200);
		const rows = await measure(page);
		expect(rows.length).toBeGreaterThan(20);
		for (const row of rows) {
			const latin = row.find(({ text }) => /^Hxg(\nHxg)?$/.test(text))!;
			for (const cell of row) {
				expect(cell.baseline, `${cell.text} at ${zoom}%`).toBeCloseTo(latin.baseline, 1);
				expect(cell.height, `${cell.text} at ${zoom}%`).toBeCloseTo(latin.height, 1);
			}
		}
	}
	expect(errors).toEqual([]);
});

test('editing Japanese text keeps the line it has in the cell', async ({ page }) => {
	await openLanding(page);
	await (
		await landingFileInput(page)
	).setInputFiles({
		name: 'EastAsian.xlsx',
		mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
		buffer: await workbookBytes(),
	});
	await expect(grid(page)).toContainText('項目');
	const host = grid(page).locator('.xg-editor-host.xg-editing');
	/** Types over D1: where the line stands in the layer that paints a formula, and its height. */
	const edited = async (text: string) => {
		await goToCell(page, 'D1');
		await grid(page).focus();
		await page.keyboard.insertText(text);
		await expect(host.locator('textarea')).toHaveValue(text);
		const line = await host.evaluate((node) => {
			const mark = document.createElement('i');
			mark.style.display = 'inline-block';
			node.querySelector('.xg-field-backdrop')!.append(mark);
			const at = mark.getBoundingClientRect().bottom - node.getBoundingClientRect().top;
			mark.remove();
			const { lineHeight, fontSize } = getComputedStyle(node.querySelector('textarea')!);
			return { at, height: lineHeight, fontSize };
		});
		await page.keyboard.press('Escape');
		await expect(host).toHaveCount(0);
		return line;
	};
	const inCell = await grid(page)
		.locator('.xg-t', { hasText: /^テスト$/ })
		.first()
		.evaluate((node) => {
			const { lineHeight, fontSize } = getComputedStyle(node);
			return { lineHeight, fontSize };
		});
	const latin = await edited('="Hxg"');
	expect(latin.fontSize).toBe(inCell.fontSize);
	expect(latin.height).toBe('normal');
	for (const word of WORDS) {
		const line = await edited(`="${word}"`);
		expect(line.at, word).toBeCloseTo(latin.at, 1);
		expect(line.height, word).toBe(inCell.lineHeight);
	}
});
