import { expect, test } from '@playwright/test';
import { choosePosition, openShapes, unfoldArrange } from './word-arrange-support';
import { savedDocument } from './saved-document';

test('ungroup keeps the native children on the canvas in consecutive stacking order', async ({
	page,
}) => {
	const fixture = new URL(
		'../../src/core/docx/__fixtures__/shapes/arrange-group.docx',
		import.meta.url,
	);
	const editor = await openShapes(page, { fixture });
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const floats = editor.locator('.dve-print-float');
	await expect(floats).toHaveCount(1);
	await editor.getByRole('tab', { name: 'Layout', exact: true }).click();
	await unfoldArrange(editor, 'Layout');
	await editor.getByRole('button', { name: 'Selection Pane', exact: true }).click();
	const pane = editor.getByRole('complementary', { name: 'Selection Pane' });
	await pane.getByRole('listitem').getByRole('button').click();
	await unfoldArrange(editor, 'Layout');
	await editor.getByRole('combobox', { name: 'Group', exact: true }).selectOption('ungroup');
	await expect(floats).toHaveCount(3);
	const { xml } = await savedDocument(page, 'ungrouped.docx');
	const heights = [...xml.matchAll(/relativeHeight="(\d+)"/g)].map((match) => Number(match[1]));
	expect(heights).toEqual([251659364, 251659365, 251659366]);
});

test('Position presets place an ellipse at the top, center and bottom of the printed page', async ({
	page,
}) => {
	const editor = await openShapes(page);
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const ellipse = editor.locator('.dve-print-float').nth(2);
	await expect(ellipse).toBeVisible();
	await ellipse.click({ force: true });
	await editor.getByRole('tab', { name: 'Layout', exact: true }).click();
	const measure = () =>
		ellipse.evaluate((element) => {
			const bounds = element.getBoundingClientRect();
			// A reflow after a Position preset swaps the float's node: a handle resolved just before
			// is detached, so report "not measurable" and let the poll resolve the new node.
			const column = element.closest('.dve-print-page')?.querySelector('.dve-print-column');
			if (!column) return null;
			const margins = column.getBoundingClientRect();
			return {
				top: bounds.top - margins.top,
				right: margins.right - bounds.right,
				bottom: margins.bottom - bounds.bottom,
				centerX: bounds.left + bounds.width / 2 - margins.left - margins.width / 2,
				centerY: bounds.top + bounds.height / 2 - margins.top - margins.height / 2,
			};
		});
	// Word aligns a drawing's effect bounds, not its extent, with the frame (floats.test.ts,
	// "aligns a floating drawing by the outside edges of its effect bounds"). The ellipse's
	// wp:effectExtent is r="25400" b="25400", so its right and bottom edges sit that far inside the
	// margins and its center sits half of it up and left of the margin center.
	const effect = 25400 / 9525;
	for (const [preset, edges] of [
		[
			'Top Right',
			[
				['top', 0],
				['right', effect],
			],
		],
		[
			'Bottom Right',
			[
				['bottom', effect],
				['right', effect],
			],
		],
		[
			'Middle Center',
			[
				['centerX', -effect / 2],
				['centerY', -effect / 2],
			],
		],
	] as const) {
		await choosePosition(editor, preset);
		for (const [edge, expected] of edges)
			await expect
				.poll(async () => {
					const measured = await measure();
					return measured ? Math.abs(measured[edge] - expected) : Number.POSITIVE_INFINITY;
				})
				.toBeLessThan(1);
	}
});

test('pane and Shift-click selections align and distribute three drawings on the canvas', async ({
	page,
}) => {
	const editor = await openShapes(page);
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const floats = editor.locator('.dve-print-float');
	await expect(floats).toHaveCount(4);
	await editor.getByRole('tab', { name: 'Layout', exact: true }).click();
	await unfoldArrange(editor, 'Layout');
	await editor.getByRole('button', { name: 'Selection Pane', exact: true }).click();
	const pane = editor.getByRole('complementary', { name: 'Selection Pane' });
	const drawings = pane.getByRole('listitem').getByRole('button');
	await drawings.nth(1).click();
	await drawings.nth(2).click({ modifiers: ['Control'] });
	await drawings.nth(3).click({ modifiers: ['Control'] });
	await expect(pane.getByRole('button', { pressed: true })).toHaveCount(3);
	await expect(editor.locator('.dve-print-float-frame')).toHaveCount(3);
	const boxes = () =>
		floats.evaluateAll((elements) =>
			elements.slice(0, 3).map((element) => {
				const box = element.getBoundingClientRect();
				return { x: box.x, y: box.y, width: box.width, height: box.height };
			}),
		);
	const align = async (value: string) => {
		await unfoldArrange(editor, 'Layout');
		await editor.getByRole('combobox', { name: 'Align', exact: true }).selectOption(value);
	};
	for (const axis of ['x', 'y'] as const) {
		const size = axis === 'x' ? 'width' : 'height';
		const gapDelta = async () => {
			const [a, b, c] = (await boxes()).sort((left, right) => left[axis] - right[axis]);
			return Math.abs(b![axis] - a![axis] - a![size] - (c![axis] - b![axis] - b![size]));
		};
		expect(await gapDelta()).toBeGreaterThan(1);
		await align(axis);
		await expect.poll(gapDelta).toBeLessThan(1);
	}
	for (const [command, axis] of [
		['left', 'x'],
		['top', 'y'],
	] as const) {
		await align(command);
		await expect
			.poll(async () => {
				const values = (await boxes()).map((box) => box[axis]);
				return Math.max(...values) - Math.min(...values);
			})
			.toBeLessThan(1);
	}
	await expect(pane.getByRole('button', { pressed: true })).toHaveCount(3);
	await drawings.nth(3).click();
	await floats.nth(3).click({ force: true, modifiers: ['Shift'] });
	await expect(pane.getByRole('button', { pressed: true })).toHaveCount(2);
	await expect(editor.locator('.dve-print-float-frame')).toHaveCount(2);
});

test('Ctrl and Shift-click extend canvas selection in Draft and Print Layout', async ({ page }) => {
	const editor = await openShapes(page);
	const selectThree = async (drawings: ReturnType<typeof editor.locator>) => {
		await drawings.nth(0).click();
		await drawings.nth(1).click({ modifiers: ['Control'] });
		await drawings.nth(2).click({ modifiers: ['Shift'] });
	};
	await selectThree(editor.locator('.ProseMirror .dve-shape-floating'));
	await expect(editor.locator('.ProseMirror .dve-drawing-secondary')).toHaveCount(2);
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	await unfoldArrange(editor, 'Layout');
	const floats = editor.locator('.dve-print-float');
	const align = editor.getByRole('combobox', { name: 'Align', exact: true });
	await floats.nth(0).click();
	await floats.nth(1).click({ modifiers: ['Control'] });
	await expect(align.locator('option[value="selected"]')).toBeEnabled();
	await expect(align.locator('option[value="x"]')).toBeDisabled();
	await floats.nth(2).click({ modifiers: ['Shift'] });
	await expect(align.locator('option[value="x"]')).toBeEnabled();
	await expect(align.locator('option[value="y"]')).toBeEnabled();
	await expect(editor.locator('.dve-print-float-frame')).toHaveCount(3);
});

test('Top Left moves a fresh canvas selection and a single undo restores its original bounds', async ({
	page,
}) => {
	const editor = await openShapes(page);
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const ellipse = editor.locator('.dve-print-float').nth(2);
	await expect(ellipse).toBeVisible();
	const offset = () =>
		ellipse.evaluateAll(([element]) => {
			const sheet = element?.closest('.dve-print-page');
			if (!element || !sheet) return null;
			const bounds = element.getBoundingClientRect();
			const pageBounds = sheet.getBoundingClientRect();
			return { x: bounds.left - pageBounds.left, y: bounds.top - pageBounds.top };
		});
	const original = { x: 0, y: 0 };
	await expect
		.poll(async () => {
			const current = await offset();
			if (!current) return false;
			Object.assign(original, current);
			return true;
		})
		.toBe(true);
	await ellipse.click({ force: true });
	await editor.getByRole('tab', { name: 'Layout', exact: true }).click();
	await choosePosition(editor, 'Top Left');
	await expect
		.poll(async () => {
			const current = await offset();
			return current !== null && (current.x !== original.x || current.y !== original.y);
		})
		.toBe(true);
	await choosePosition(editor, 'Top Left');
	await expect(editor.locator('.ProseMirror').first()).toBeFocused();
	await page.keyboard.press('Control+z');
	await expect.poll(offset).toEqual(original);
});

test('Bring Forward and Send Backward change which drawing paints over an overlap', async ({
	page,
}) => {
	const editor = await openShapes(page);
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const floats = editor.locator('.dve-print-float');
	await expect(floats).toHaveCount(4);
	const key = (i: number) =>
		floats.nth(i).evaluate((element) => {
			const { blockId, floatIndex } = (element as HTMLElement).dataset;
			return `[data-block-id="${blockId}"][data-float-index="${floatIndex}"]`;
		});
	const rectangle = await key(0);
	const arrow = await key(1);
	await editor.getByRole('tab', { name: 'Layout', exact: true }).click();
	await unfoldArrange(editor, 'Layout');
	await editor.getByRole('button', { name: 'Selection Pane', exact: true }).click();
	const pane = editor.getByRole('complementary', { name: 'Selection Pane' });
	for (const name of ['Arrow: Right 2', 'Rectangle 1']) {
		await pane.getByRole('button', { name, exact: true }).click();
		await choosePosition(editor, 'Top Left');
	}
	const arrowFloat = floats.and(editor.locator(arrow));
	const top = () =>
		editor.evaluate(
			(host, { rectangle, arrow }) => {
				const root = host.shadowRoot!;
				const a = root.querySelector(`.dve-print-float${rectangle}`)?.getBoundingClientRect();
				const b = root.querySelector(`.dve-print-float${arrow}`)?.getBoundingClientRect();
				if (!a || !b) return undefined;
				const left = Math.max(a.left, b.left);
				const right = Math.min(a.right, b.right);
				const top = Math.max(a.top, b.top);
				const bottom = Math.min(a.bottom, b.bottom);
				if (left >= right || top >= bottom) return undefined;
				const hit = root
					.elementFromPoint((left + right) / 2, (top + bottom) / 2)
					?.closest('.dve-print-float');
				if (hit?.matches(arrow)) return 'arrow';
				if (hit?.matches(rectangle)) return 'rectangle';
				return undefined;
			},
			{ rectangle, arrow },
		);
	await expect(arrowFloat).toBeVisible();
	await expect.poll(top).toBe('arrow');
	await unfoldArrange(editor, 'Layout');
	await editor
		.getByRole('combobox', { name: 'Bring Forward', exact: true })
		.selectOption('forward');
	await expect.poll(top).toBe('rectangle');
	await unfoldArrange(editor, 'Layout');
	await editor
		.getByRole('combobox', { name: 'Send Backward', exact: true })
		.selectOption('backward');
	await expect.poll(top).toBe('arrow');
});

test('one floating shape aligns to the margin or page and leaves Group disabled', async ({
	page,
}) => {
	const editor = await openShapes(page);
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const ellipse = editor.locator('.dve-print-float').nth(2);
	await ellipse.click({ force: true });
	await editor.getByRole('tab', { name: 'Layout', exact: true }).click();
	await unfoldArrange(editor, 'Layout');
	const align = editor.getByRole('combobox', { name: 'Align', exact: true });
	const group = editor.getByRole('combobox', { name: 'Group', exact: true });
	await expect(align).toBeEnabled();
	for (const value of ['selected', 'x', 'y'])
		await expect(align.locator(`option[value="${value}"]`)).toBeDisabled();
	await expect(group).toBeDisabled();
	await expect(group).toHaveAccessibleDescription(
		'Select two or more floating shapes in one paragraph.',
	);
	for (const [target, selector] of [
		['margin', '.dve-print-column'],
		['page', '.dve-print-page'],
	] as const) {
		await align.selectOption(target);
		await align.selectOption('right');
		await expect
			.poll(() =>
				ellipse.evaluateAll(([element], selector) => {
					const sheet = element?.closest('.dve-print-page');
					if (!element || !sheet) return Infinity;
					const reference = sheet.matches(selector) ? sheet : sheet.querySelector(selector);
					if (!reference) return Infinity;
					// Word aligns the effect bounds: the ellipse's wp:effectExtent r="25400" stays inside.
					const effect = 25400 / 9525;
					return Math.abs(
						reference.getBoundingClientRect().right -
							element.getBoundingClientRect().right -
							effect,
					);
				}, selector),
			)
			.toBeLessThan(1);
	}
});

test('the print selection frame rotates around the shape center', async ({ page }) => {
	const editor = await openShapes(page);
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	await editor.locator('.dve-print-float').nth(2).click({ force: true });
	const frame = editor.locator('.dve-print-float-frame');
	const starting = await frame.boundingBox();
	expect(starting).not.toBeNull();
	await editor.getByRole('tab', { name: 'Layout', exact: true }).click();
	await unfoldArrange(editor, 'Layout');
	await editor.getByRole('combobox', { name: 'Rotate', exact: true }).selectOption('right');
	await expect(frame).toHaveCSS('rotate', '90deg');
	await expect
		.poll(async () => {
			const rotated = await frame.boundingBox();
			if (!rotated || !starting) return Infinity;
			return Math.max(
				Math.abs(rotated.width - starting.height),
				Math.abs(rotated.height - starting.width),
			);
		})
		.toBeLessThan(1);
});
