import { expect, test, type Page } from '@playwright/test';
import { createEditSession, getCell, loadXlsx, saveXlsx } from 'ooxml-core/xlsx';
import { combinedNotice, saveConflict } from '../docx/save-conflict';
import {
	editor,
	editorProperty,
	formulaBarValue,
	FRAMEWORKS,
	goToCell,
	newWorkbook,
	pageErrors,
	typeInActiveCell,
} from './helpers';
import { graphDouble, openCloudPlace, signIn } from './support/onedrive-graph';

/**
 * Somebody else saves the OneDrive workbook that is open in the standalone editor. Separate changes
 * are combined and shown; both changing one cell opens the conflict dialog.
 */
type Graph = Awaited<ReturnType<typeof graphDouble>>;
const plan = (graph: Graph) => graph.items.find((item) => item.id === 'item-plan')!;

async function changeRemotely(graph: Graph, cells: [row: number, column: number, input: string][]) {
	const item = plan(graph);
	const book = await loadXlsx(item.bytes!);
	const session = createEditSession(book);
	for (const [row, column, input] of cells) session.setCellInput(0, row, column, input);
	item.bytes = await saveXlsx(book);
	item.eTag = `"remote-${cells.length}-${item.eTag.length}"`;
}
const stored = async (graph: Graph, row: number, column: number) =>
	getCell((await loadXlsx(plan(graph).bytes!)).sheets[0]!, row, column)?.value;

async function openPlan(page: Page, framework: string): Promise<Graph> {
	const graph = await graphDouble(page);
	await newWorkbook(page, framework);
	await openCloudPlace(page);
	await signIn(page);
	const cloud = editor(page).locator('office-ui-cloud-files');
	await cloud.locator('[data-view="files"]').click();
	await cloud.locator('[data-entry]', { hasText: 'Plan.xlsx' }).click();
	await expect.poll(() => editorProperty<string>(page, 'fileName')).toBe('Plan.xlsx');
	await expect(editor(page).locator('[part="sheet-tabs"]')).toContainText('Cloud plan');
	return graph;
}
async function type(page: Page, cell: string, value: string) {
	await goToCell(page, cell);
	await typeInActiveCell(page, value);
	await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(true);
}
async function cellShows(page: Page, cell: string, value: string) {
	await goToCell(page, cell);
	expect(await formulaBarValue(page)).toBe(value);
}

for (const framework of FRAMEWORKS)
	test(`${framework}: a version is chosen for a cell both changed, and the workbook shows the result`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		const graph = await openPlan(page, framework);
		await type(page, 'B2', '42');
		await changeRemotely(graph, [
			[1, 1, '7'],
			[4, 3, 'Theirs'],
		]);
		await page.keyboard.press('Control+s');
		const conflict = saveConflict(page);
		await expect(conflict.dialog).toBeVisible({ timeout: 30_000 });

		// Escape keeps on editing: nothing is saved and nothing is lost.
		await page.keyboard.press('Escape');
		await expect(conflict.dialog).toHaveCount(0);
		expect(await editorProperty<boolean>(page, 'dirty')).toBe(true);
		expect(graph.uploads).toHaveLength(0);

		await page.keyboard.press('Control+s');
		await conflict.action('choose').click();
		await expect(conflict.overlaps).toHaveCount(1);
		await expect(conflict.overlaps).toContainText('B2');
		await conflict.overlaps.locator('input[value="mine"]').check();
		await conflict.apply.click();
		await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(false);
		expect(graph.uploads).toHaveLength(1);
		expect(await stored(graph, 1, 1)).toBe(42);
		expect(await stored(graph, 4, 3)).toBe('Theirs');
		await expect(combinedNotice(page)).toBeVisible();
		await cellShows(page, 'B2', '42');
		await cellShows(page, 'D5', 'Theirs');

		// The next save is an ordinary one, from the combined workbook.
		await type(page, 'A9', 'Later');
		await page.keyboard.press('Control+s');
		await expect.poll(() => graph.uploads.length).toBe(2);
		await expect(combinedNotice(page)).toHaveCount(0);
		expect(await stored(graph, 4, 3)).toBe('Theirs');
		expect(errors).toEqual([]);
	});

test('separate changes are combined and shown without a question', async ({ page }) => {
	const graph = await openPlan(page, 'vanilla');
	await type(page, 'B2', '42');
	await changeRemotely(graph, [[4, 3, 'Theirs']]);
	await page.keyboard.press('Control+s');
	await expect.poll(() => editorProperty<boolean>(page, 'dirty')).toBe(false);
	await expect(saveConflict(page).dialog).toHaveCount(0);
	await cellShows(page, 'D5', 'Theirs');
	await cellShows(page, 'B2', '42');
});
