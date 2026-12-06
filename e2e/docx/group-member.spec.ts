import { expect, test } from '@playwright/test';
import JSZip from 'jszip';
import { groupDrawing, picturePackage } from '../../src/core/docx/test-support/picture-package';
import { reopenDocument } from './helpers';

const FRAMEWORKS = ['vanilla', 'react', 'vue', 'angular', 'svelte', 'solid'];

const members = (xml: string) =>
	[...xml.matchAll(/<(wps:wsp|pic:pic)>[^]*?<\/\1>/g)].map((match) => match[0]);

for (const framework of FRAMEWORKS)
	test(`${framework}: selects, moves and deletes one member of a drawing group like Word`, async ({
		page,
	}) => {
		await page.goto(`/?framework=${framework}`);
		// A red rectangle (0, 0), the test picture (120, 10) and a blue ellipse (120, 70), 240 x 120 px.
		await reopenDocument(page, 'group.docx', await picturePackage(`<w:p>${groupDrawing()}</w:p>`));
		const editor = page.locator('docx-editor');
		const group = editor.locator('.ProseMirror .dve-shape').first();
		await expect(group).toBeVisible();
		const zoom = await group.evaluate(
			(element) => element.getBoundingClientRect().width / (element as HTMLElement).offsetWidth,
		);
		const at = async (x: number, y: number) => {
			const box = (await group.boundingBox())!;
			return { x: box.x + x * zoom, y: box.y + y * zoom };
		};
		// The first click selects the group, the second the member under the pointer.
		const red = await at(50, 50);
		await page.mouse.click(red.x, red.y);
		await expect(group).toHaveClass(/dve-shape-selected/);
		await page.mouse.click(red.x, red.y);
		const frame = group.locator('.dve-group-member');
		await expect(frame).toBeVisible();
		expect(await frame.evaluate((element) => (element as HTMLElement).style.width)).toBe('100px');

		// Dragging moves the member alone, 40 px to the right.
		await page.mouse.move(red.x, red.y);
		await page.mouse.down();
		await page.mouse.move(red.x + 20 * zoom, red.y, { steps: 2 });
		await page.mouse.move(red.x + 40 * zoom, red.y, { steps: 2 });
		await page.mouse.up();
		await expect
			.poll(() => frame.evaluate((element) => (element as HTMLElement).style.left))
			.toBe('40px');

		// The ellipse: picked and deleted; Esc then leaves the group selected.
		const blue = await at(170, 90);
		await page.mouse.click(blue.x, blue.y);
		await expect
			.poll(() => frame.evaluate((element) => (element as HTMLElement).style.top))
			.toBe('70px');
		await page.keyboard.press('Delete');
		await expect(group).toHaveClass(/dve-shape-selected/);
		await page.screenshot({ path: `test-results/group-member-${framework}.png` });

		const bytes = Buffer.from(
			await editor.evaluate(async (node) =>
				Array.from(await (node as unknown as { saveBytes(): Promise<Uint8Array> }).saveBytes()),
			),
		);
		const xml = await (await JSZip.loadAsync(bytes)).file('word/document.xml')!.async('string');
		const saved = members(xml);
		expect(saved).toHaveLength(2);
		expect(saved[0]).toContain('<a:off x="381000" y="0"/>');
		// The picture member is written as it was read.
		expect(saved[1]).toContain('<a:off x="1143000" y="95250"/><a:ext cx="952500" cy="476250"/>');
		expect(xml).not.toContain('ellipse');
	});
