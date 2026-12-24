import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { fileCommand } from '../suite/suite-check-init.mjs';
const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { expect } = require('@playwright/test');
const { inspectDocx, setDocxRunText, readXlsxRange, setXlsxCells } =
	await import('../../src/core/dist/automation/index.mjs');
const { inspectPresentationText, setPresentationRunText } =
	await import('../../src/core/dist/pptx/index.mjs');
const { editVsdx, parseVsdx } = await import('../../src/core/dist/visio/index.mjs');

/** What somebody else does to the stored file: a change next to the ones these checks make. */
export async function changeRemotely(remote, kind) {
	if (kind === 'docx') {
		const paragraph = (await inspectDocx(remote.bytes)).blocks.find(
			(block) => block.type === 'paragraph',
		);
		remote.bytes = Buffer.from(
			(
				await setDocxRunText(
					remote.bytes,
					paragraph.id,
					0,
					`Remote collaboration: ${paragraph.runs[0].text}`,
				)
			).bytes,
		);
	} else if (kind === 'xlsx') {
		remote.bytes = Buffer.from(
			(await setXlsxCells(remote.bytes, 0, [{ address: 'B1', input: 'Remote collaboration' }]))
				.bytes,
		);
	} else if (kind === 'pptx') {
		const element = (await inspectPresentationText(remote.bytes)).slides[0].elements.find(
			(shape) => shape.text,
		);
		assert.ok(element);
		remote.bytes = Buffer.from(
			await setPresentationRunText(remote.bytes, 0, element.id, 0, 'Remote collaboration'),
		);
	} else {
		remote.bytes = Buffer.from(
			(
				await editVsdx(remote.bytes, [
					{ type: 'format-shape', pageId: '0', shapeId: '1', fillColor: '#00FF00' },
				])
			).bytes,
		);
	}
	remote.revision++;
}

/** Two independently changed saved files must become one cloud item, without recovery UI. */
export async function checkConcurrentMerges({ page, cloud, openCloud, edit }) {
	for (const kind of ['docx', 'xlsx', 'pptx', 'vsdx']) {
		await openCloud(kind);
		await edit(kind, 'Local collaboration');
		const remote = cloud.files.get(kind);
		await changeRemotely(remote, kind);
		const writes = cloud.writes.length;
		await fileCommand(page, 'save');
		await expect.poll(() => cloud.writes.length).toBe(writes + 1);
		await expect(page.locator('#save-state')).toHaveText('Saved to OneDrive');
		await expect(page.locator('office-ui-save-conflict')).toHaveCount(0);
		if (kind === 'docx') {
			const text = JSON.stringify(await inspectDocx(remote.bytes));
			assert.match(text, /Local collaboration/u);
			assert.match(text, /Remote collaboration/u);
			await expect(page.locator('.document-host:not([hidden]) docx-editor')).toContainText(
				'Remote collaboration',
			);
		} else if (kind === 'xlsx') {
			assert.equal(
				(await readXlsxRange(remote.bytes, 0, 'A1')).cells[0].value,
				'Local collaboration',
			);
			assert.equal(
				(await readXlsxRange(remote.bytes, 0, 'B1')).cells[0].value,
				'Remote collaboration',
			);
			await expect
				.poll(() =>
					page
						.locator('.document-host:not([hidden]) xlsx-editor')
						.evaluate((editor) => editor.workbook.sheets[0].rows.get(0)?.get(1)?.value),
				)
				.toBe('Remote collaboration');
		} else if (kind === 'pptx') {
			const presentation = await inspectPresentationText(remote.bytes);
			assert.equal(presentation.slides.length, 3);
			assert.match(JSON.stringify(presentation), /Remote collaboration/u);
			await expect(
				page.locator('.document-host:not([hidden]) [aria-label="Go to slide 3"]'),
			).toBeVisible();
		} else {
			const text = JSON.stringify(await parseVsdx(remote.bytes));
			assert.match(text, /Local collaboration/u);
			assert.match(text, /00ff00/iu);
			await expect(page.locator('.document-host:not([hidden]) visio-viewer')).toContainText(
				'Local collaboration',
			);
		}
		console.log(
			`${kind}: concurrent local and remote edits combined into the same saved file and editor`,
		);
	}
}

const MINE = 'Kept on this device';
const THEIRS = 'Written by somebody else';

/** Both sides replaced the same text: Save must ask, write nothing and keep both versions. */
export async function checkOverlappingText({ page, cloud, openCloud, edit }) {
	for (const kind of ['pptx', 'vsdx']) {
		await openCloud(kind);
		const remote = cloud.files.get(kind);
		if (kind === 'pptx') {
			const title = (await inspectPresentationText(remote.bytes)).slides[0].elements.find(
				(shape) => shape.text,
			);
			assert.ok(title);
			const host = page.locator('.document-host:not([hidden])');
			await host.locator('[aria-label="Go to slide 1"]').click();
			await host
				.locator('[data-pptx-viewport] [data-pptx-element="true"]')
				.filter({ hasText: title.text.trim() })
				.first()
				.dblclick();
			await expect(host.locator('[data-inline-editor]').first()).toBeVisible();
			await page.keyboard.press('ControlOrMeta+A');
			await page.keyboard.type(MINE);
			await page.keyboard.press('Escape');
			remote.bytes = Buffer.from(
				await setPresentationRunText(remote.bytes, 0, title.id, 0, THEIRS),
			);
		} else {
			await edit(kind, MINE);
			remote.bytes = Buffer.from(
				(
					await editVsdx(remote.bytes, [
						{ type: 'replace-plain-text', pageId: '0', shapeId: '1', text: THEIRS },
					])
				).bytes,
			);
		}
		remote.revision++;
		const theirs = Buffer.from(remote.bytes);
		const writes = cloud.writes.length;
		await fileCommand(page, 'save');
		await expect(page.locator('office-ui-save-conflict dialog')).toBeVisible();
		assert.equal(cloud.writes.length, writes, `${kind}: nothing is written before the choice`);
		await page.locator('office-ui-save-conflict [data-action=copy]').click();
		await expect.poll(() => cloud.writes.length).toBe(writes + 1);
		await expect(page.locator('#save-state')).toHaveText('Saved to OneDrive');
		const text = async (bytes) =>
			JSON.stringify(
				kind === 'pptx' ? await inspectPresentationText(bytes) : await parseVsdx(bytes),
			);
		const copy = cloud.files.get(cloud.writes.at(-1));
		assert.notEqual(copy.id, kind);
		assert.match(await text(copy.bytes), new RegExp(MINE, 'u'));
		assert.deepEqual(remote.bytes, theirs);
		assert.match(await text(remote.bytes), new RegExp(THEIRS, 'u'));
		console.log(`${kind}: edits to the same text asked first and kept both versions`);
	}
}

/** Two overlaps in Excel and one in Word: a version for each is saved into the same file. */
export async function checkChoicePerOverlap({ page, cloud, openCloud, edit }) {
	for (const kind of ['docx', 'xlsx']) {
		await openCloud(kind);
		if (kind === 'docx') {
			// Added text would be combined with the other version's: replace the paragraph.
			await page
				.locator('.document-host:not([hidden]) docx-editor [contenteditable=true]')
				.first()
				.click();
			await page.keyboard.press('ControlOrMeta+A');
			await page.keyboard.type(MINE);
		} else await edit(kind, MINE);
		const remote = cloud.files.get(kind);
		if (kind === 'docx') {
			const paragraph = (await inspectDocx(remote.bytes)).blocks.findLast(
				(block) => block.type === 'paragraph',
			);
			remote.bytes = Buffer.from(
				(await setDocxRunText(remote.bytes, paragraph.id, paragraph.runs.length - 1, THEIRS)).bytes,
			);
		} else {
			remote.bytes = Buffer.from(
				(
					await setXlsxCells(remote.bytes, 0, [
						{ address: 'A1', input: THEIRS },
						{ address: 'C3', input: 'Only theirs' },
					])
				).bytes,
			);
		}
		remote.revision++;
		const writes = cloud.writes.length;
		await fileCommand(page, 'save');
		await page.locator('office-ui-save-conflict [data-action=choose]').click();
		const list = page.locator('office-ui-save-conflict');
		await expect(list.getByRole('heading')).toBeFocused();
		const group = list.getByRole('group');
		await expect(group).toHaveCount(1);
		await expect(group).toHaveAccessibleName(kind === 'docx' ? /^Paragraph \d+$/u : 'Sheet1!A1');
		const apply = list.locator('[data-apply]');
		await expect(apply).toBeDisabled();
		await expect(list.getByRole('status')).toHaveText('0 of 1 resolved');
		const pick = kind === 'docx' ? 'My changes' : 'Changes by others';
		// By keyboard: Space chooses the focused option, an arrow key the other one.
		await group.getByRole('radio', { name: /^My changes/u }).focus();
		await page.keyboard.press('Space');
		if (pick === 'Changes by others') await page.keyboard.press('ArrowDown');
		await expect(group.getByRole('radio', { name: new RegExp(`^${pick}`, 'u') })).toBeChecked();
		await expect(list.getByRole('status')).toHaveText('1 of 1 resolved');
		assert.equal(cloud.writes.length, writes, `${kind}: nothing is written before Apply`);
		if (process.env.OVERLAPS_SHOT)
			await page
				.locator('office-ui-save-conflict dialog')
				.screenshot({ path: `${process.env.OVERLAPS_SHOT}-${kind}.png` });
		await apply.press('Enter');
		await expect.poll(() => cloud.writes.length).toBe(writes + 1);
		await expect(page.locator('#save-state')).toHaveText('Saved to OneDrive');
		assert.equal(cloud.writes.at(-1), kind);
		if (kind === 'docx') {
			const text = JSON.stringify(await inspectDocx(remote.bytes));
			assert.match(text, new RegExp(MINE, 'u'));
			assert.doesNotMatch(text, new RegExp(THEIRS, 'u'));
		} else {
			const value = async (address) =>
				(await readXlsxRange(remote.bytes, 0, address)).cells[0].value;
			assert.equal(await value('A1'), THEIRS);
			assert.equal(await value('C3'), 'Only theirs');
		}
		console.log(`${kind}: the version chosen for each overlap was saved into the same file`);
	}
}
