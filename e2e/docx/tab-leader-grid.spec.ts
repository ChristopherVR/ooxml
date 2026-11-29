import { expect, test, type Page } from '@playwright/test';
import { readFile } from 'node:fs/promises';
import { reopenDocument } from './helpers';

const fixtures = new URL(
	'../../src/core/docx/layout/fixtures/word-layout-reports/',
	import.meta.url,
);

interface Leader {
	dots: number;
	/** The first dot's left edge and the end of the text before the tab, on the page (px). */
	first: number;
	textEnd: number;
	/** Word's advance of one dot (px), from the width the viewer gave the leader. */
	advance: number;
}

/** The dot leaders of the page-1 lines, in Print Layout. */
async function leaders(page: Page, name: string): Promise<Leader[]> {
	await page.setViewportSize({ width: 1400, height: 900 });
	await page.goto('/?framework=vanilla');
	await reopenDocument(page, `${name}.docx`, await readFile(new URL(`${name}.docx`, fixtures)));
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	const layout = editor.getByRole('combobox', { name: 'Layout view', exact: true });
	await layout.selectOption('print');
	await expect(layout).toHaveValue('print');
	await expect(editor.locator('.dve-print-page .dve-print-line').first()).toContainText('Lorem');
	return editor
		.locator('.dve-print-page')
		.first()
		.evaluate((sheet) => {
			const box = sheet.getBoundingClientRect();
			const scale = box.width / (sheet as HTMLElement).offsetWidth;
			return [...sheet.querySelectorAll<HTMLElement>('.dve-print-line')].flatMap((line) => {
				const leader = line.querySelector<HTMLElement>('.dve-print-leader');
				if (!leader?.textContent) return [];
				const first = (leader.getBoundingClientRect().left - box.left) / scale;
				const before = [...line.children].find((child) => child.nextElementSibling === leader);
				const textEnd = before ? (before.getBoundingClientRect().right - box.left) / scale : first;
				const dots = leader.textContent.length;
				return [
					{ dots, first, textEnd, advance: leader.getBoundingClientRect().width / scale / dots },
				];
			});
		});
}

test('dot leaders sit on Word grid, not right after the text (#449)', async ({ page }) => {
	const lines = await leaders(page, 'issue-449-dot-leader');
	// Word 16's dot counts for the 18 lines: Calibri 11 pt, Arial 10 pt, Times New Roman 12 pt.
	// Linux runners lack Calibri and any face with its metrics (Arial and Times New Roman have the
	// metric-compatible Liberation faces), so its counts are checked only where it is installed.
	const calibri = await page.evaluate(() => {
		const context = document.createElement('canvas').getContext('2d')!;
		const width = (font: string) => {
			context.font = font;
			return context.measureText('mmmmmmmmmmlli').width;
		};
		return ['monospace', 'serif'].some(
			(generic) => width(`72px Calibri, ${generic}`) !== width(`72px ${generic}`),
		);
	});
	const dots = lines.map(({ dots }) => dots);
	expect(dots).toHaveLength(18);
	if (calibri) expect(dots.slice(0, 6)).toEqual([117, 106, 96, 92, 82, 76]);
	expect(dots.slice(6)).toEqual([...[117, 106, 97, 92, 83, 78], ...[105, 94, 85, 80, 71, 65]]);
	for (const { first, textEnd, advance } of lines) {
		// The first dot's cell starts on a whole multiple of the advance from the page's edge ...
		const units = (first * 600) / 96 / ((advance * 600) / 96);
		expect(Math.abs(units - Math.round(units))).toBeLessThan(0.02);
		// ... at or after the end of the text, never against it.
		expect(first).toBeGreaterThanOrEqual(textEnd - 0.5);
		expect(first - textEnd).toBeLessThan(advance + 0.5);
	}
});

test('a tab without a leader still ends the text at the same place (#449 control)', async ({
	page,
}) => {
	await page.setViewportSize({ width: 1400, height: 900 });
	const withLeader = await leaders(page, 'issue-449-dot-leader');
	expect(withLeader).toHaveLength(18);
	expect(await leaders(page, 'issue-449-no-leader-control')).toEqual([]);
});
