import { expect, test, type Page } from '@playwright/test';
import {
	createEditSession,
	createWorkbook,
	loadXlsx,
	pictureAnchorAt,
	saveXlsx,
} from 'ooxml-core/xlsx';
import { encodePng } from '../../src/core/drawingml/raster-encode';
import { editor, FRAMEWORKS, openLanding, pageErrors, ribbon } from './helpers';

// Page Layout > Arrange: grouping a shape, a picture and a chart (then a group with another
// drawing), rotation and flip disabled for a group that holds a chart, hiding a chart in the
// Selection Pane, ordering inside a group, and the saved group read back.
async function workbookBytes(): Promise<Buffer> {
	const book = createWorkbook();
	const edit = createEditSession(book, { recalc: false });
	edit.setRangeValues(0, { row: 0, col: 0 }, [
		['a', 1],
		['b', 2],
	]);
	edit.addShape(0, pictureAnchorAt({ row: 2, col: 4 }, 120, 60), {
		kind: 'preset',
		preset: 'rect',
		name: 'Box',
	});
	edit.addImage(
		0,
		encodePng(40, 20, new Uint8Array(40 * 20 * 3).fill(180)),
		'image/png',
		pictureAnchorAt({ row: 8, col: 4 }, 80, 40),
		'Logo',
	);
	edit.addChart(0, {
		anchor: {
			from: { row: 14, col: 4, rowOffset: 0, colOffset: 0 },
			to: { row: 22, col: 9, rowOffset: 0, colOffset: 0 },
		},
		chartType: 'column',
		title: 'Sales',
		showLegend: true,
		series: [
			{
				valuesRef: 'Sheet1!$B$1:$B$2',
				categoriesRef: 'Sheet1!$A$1:$A$2',
				categories: [],
				values: [],
			},
		],
	});
	return Buffer.from(await saveXlsx(book));
}

const saveBytes = (page: Page) =>
	editor(page).evaluate(async (element) => {
		const blob = await (element as unknown as { save(): Promise<Blob> }).save();
		return Array.from(new Uint8Array(await blob.arrayBuffer()));
	});

for (const framework of FRAMEWORKS) {
	test(`groups mixed drawings, orders inside the group and saves it (${framework})`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await page.setViewportSize({ width: 1800, height: 1000 });
		await openLanding(page, framework);
		await page.locator('#landing-file').setInputFiles({
			name: 'arrange.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: await workbookBytes(),
		});
		const host = editor(page);
		await expect(host.locator('.xg-shape[aria-label="Box"]').first()).toBeVisible();
		await ribbon(page).getByRole('tab', { name: 'Page Layout', exact: true }).click();
		await ribbon(page).getByRole('button', { name: 'Selection Pane', exact: true }).click();
		const pane = host.locator('.xve-selection-pane');
		const rows = pane.locator('li > button:not([data-visibility]):not([data-group-path])');
		await expect(rows).toHaveCount(3);
		// Top of the stack first: Chart, Logo, Box.
		await rows.nth(0).click();
		await rows.nth(1).click({ modifiers: ['Control'] });
		await rows.nth(2).click({ modifiers: ['Control'] });

		const arrange = (name: string) => ribbon(page).getByRole('button', { name, exact: true });
		const menuItem = (name: string) => host.getByRole('menuitem', { name, exact: true });
		await arrange('Group').click();
		await expect(menuItem('Group')).toBeEnabled();
		await menuItem('Group').click();

		// One group, with the picture and the chart painted inside its SVG.
		const group = host.locator('.xg-shape').first();
		await expect(group.locator('svg image')).toHaveCount(1);
		await expect(group.locator('svg svg').first()).toBeVisible();
		await expect(rows).toHaveCount(1);
		await expect(pane.locator('button[data-group-path]')).toHaveCount(3);

		// Excel will not turn or flip a group that holds a chart.
		await rows.first().click();
		const rotate = arrange('Rotate');
		await expect(rotate).toBeDisabled();
		await expect(rotate).toHaveAttribute('aria-description', /Charts, SmartArt and form controls/);

		// Bring Forward moves the picked child inside its group, one undo step.
		const items = pane.locator('button[data-group-path]');
		await items.filter({ hasText: 'Box' }).click();
		await arrange('Bring Forward').click();
		const after = await saveBytes(page);
		const saved = await loadXlsx(Buffer.from(after));
		const stored = saved.sheets[0]?.drawings[0];
		expect(stored?.kind === 'unsupported' && stored.shape?.children?.map((c) => c.kind)).toEqual([
			'picture',
			'shape',
			'graphicFrame',
		]);
		await host.getByRole('button', { name: 'Undo', exact: true }).click();
		const undone = await loadXlsx(Buffer.from(await saveBytes(page)));
		const original = undone.sheets[0]?.drawings[0];
		expect(
			original?.kind === 'unsupported' && original.shape?.children?.map((c) => c.kind),
		).toEqual(['shape', 'picture', 'graphicFrame']);

		// Ungroup, then Regroup puts the same drawings back.
		await rows.first().click();
		await arrange('Group').click();
		await menuItem('Ungroup').click();
		await expect(rows).toHaveCount(3);
		await rows.nth(0).click();
		await rows.nth(1).click({ modifiers: ['Control'] });
		await rows.nth(2).click({ modifiers: ['Control'] });
		await arrange('Group').click();
		await menuItem('Regroup').click();
		await expect(rows).toHaveCount(1);
		expect(errors).toEqual([]);
	});

	test(`hides a chart from the Selection Pane and keeps it hidden when saved (${framework})`, async ({
		page,
	}) => {
		const errors = pageErrors(page);
		await openLanding(page, framework);
		await page.locator('#landing-file').setInputFiles({
			name: 'arrange.xlsx',
			mimeType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
			buffer: await workbookBytes(),
		});
		const host = editor(page);
		await expect(host.locator('.xg-chart').first()).toBeVisible();
		await ribbon(page).getByRole('tab', { name: 'Page Layout', exact: true }).click();
		// Arrange folds into one button when the tab is wider than the window (Linux CI's wider font
		// does that at the default size); its controls exist only once the fold is opened.
		const fold = ribbon(page).locator(
			'.ribbon-group[data-label="Arrange"][data-collapsed] .ribbon-overflow-button',
		);
		const selectionPane = ribbon(page).getByRole('button', { name: 'Selection Pane', exact: true });
		await expect(selectionPane.or(fold)).toBeVisible();
		if (await fold.isVisible()) await fold.click();
		await selectionPane.click();
		await host
			.getByRole('button', { name: /^Hide Drawing: /i })
			.first()
			.click();
		await expect(host.locator('.xg-chart')).toHaveCount(0);
		const loaded = await loadXlsx(Buffer.from(await saveBytes(page)));
		expect(loaded.sheets[0]?.drawings.find((drawing) => drawing.kind === 'chart')).toMatchObject({
			hidden: true,
		});
		expect(errors).toEqual([]);
	});
}
