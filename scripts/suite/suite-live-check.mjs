/** Live changes of a OneDrive file in the Office app, with HTTP doubles kept in the test runner. */
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { interceptOneDrive } from '../test-support/onedrive-http.mjs';
import { changeRemotely } from '../test-support/onedrive-merge-checks.mjs';

const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { chromium, expect } = require('@playwright/test');
const { createDocx, createXlsx, inspectDocx, readXlsxRange } =
	await import('../../src/core/dist/automation/index.mjs');
const { createPresentationFromOutline, inspectPresentationText } =
	await import('../../src/core/dist/pptx/index.mjs');
const { parseVsdx } = await import('../../src/core/dist/visio/index.mjs');
const { fixture, shape, cell, rectangle } = await import('../../src/core/visio/test-fixtures.ts');
const fixtures = {
	docx: await createDocx(['Shared Word document.']),
	xlsx: await createXlsx(['Sheet1']),
	pptx: await createPresentationFromOutline([{ title: 'Shared PowerPoint' }]),
	vsdx: await fixture({
		pages: [
			{
				id: '0',
				contents: `<Shapes>${shape('1', cell('PinX', 2) + cell('PinY', 3) + cell('Width', 2) + cell('Height', 1) + rectangle + '<Text>Shared Visio drawing.</Text>')}</Shapes>`,
			},
		],
	}),
};
const kinds = (process.env.SUITE_LIVE_KINDS ?? 'docx,xlsx,pptx,vsdx').split(',');
const base = process.env.SUITE_URL ?? 'http://127.0.0.1:8146';
/** The revision is asked for every five seconds, and a save follows a pause in typing. */
const LIVE = { timeout: 30_000 };

const browser = await chromium.launch();
const context = await browser.newContext({
	viewport: { width: 1440, height: 1000 },
	serviceWorkers: 'block',
});
await context.addInitScript(() => {
	globalThis.ooxmlSkipStart = true;
	try {
		if (!localStorage.getItem('ooxml-suite-settings'))
			localStorage.setItem('ooxml-suite-settings', JSON.stringify({ layout: 'office' }));
	} catch {}
	globalThis.ooxmlOneDriveOptions = {
		getAccessToken: async () => 'test-only-token',
		canWrite: () => true,
		live: { notifications: false, pollMs: 5000 },
	};
});
const cloud = await interceptOneDrive(context, fixtures);
const page = await context.newPage();
page.setDefaultTimeout(30_000);
const errors = [];
page.on('pageerror', (error) => errors.push(error.message));

const host = page.locator('.document-host:not([hidden])');
const state = page.locator('#save-state');

async function openCloud(kind) {
	await page.locator('#rail [data-cloud]').click();
	const link = page.locator('#cloud-files .link input');
	await link.fill(`https://tenant.sharepoint.com/links/${kind}`);
	await link.press('Enter');
	await expect(page.locator('#cloud-view')).toBeHidden();
	await expect(state).toContainText('OneDrive');
}
/** Types into the document as a user would. */
async function edit(kind, value) {
	if (kind === 'docx') {
		await host.locator('docx-editor [contenteditable=true]').first().click();
		await page.keyboard.press('Control+End');
		await page.keyboard.type(` ${value}`);
	} else if (kind === 'xlsx') {
		await host.locator('xlsx-editor').evaluate((editor) => {
			editor.select('A1');
			editor.focusGrid();
		});
		await page.keyboard.press('F2');
		await page.keyboard.press('Control+A');
		await page.keyboard.type(value);
		await page.keyboard.press('Enter');
	} else if (kind === 'pptx')
		await host.getByRole('button', { name: 'New Slide', exact: true }).click();
	else
		await host
			.locator('visio-viewer')
			.evaluate((editor, text) => editor.replacePlainText('0', '1', text), value);
}
/** What the open document says, as far as `changeRemotely` and `edit` change it. */
const shown = {
	docx: () => host.locator('docx-editor [contenteditable=true]').first().innerText(),
	xlsx: () =>
		host.locator('xlsx-editor').evaluate((editor) => {
			const row = editor.workbook.sheets[0].rows.get(0);
			return [row?.get(0)?.value, row?.get(1)?.value].join(' | ');
		}),
	pptx: async () => {
		const slides = await host.locator('[aria-roledescription=slide]').allInnerTexts();
		return slides.join(' | ');
	},
	vsdx: () =>
		host
			.locator('visio-viewer')
			.evaluate(({ controller }) => JSON.stringify(controller.state.document)),
};
const REMOTE = { vsdx: /00FF00/iu };
const remoteMark = (kind) => REMOTE[kind] ?? /Remote collaboration/u;
/** The stored file as text, for the marks of both sides. */
const stored = {
	docx: async (bytes) => JSON.stringify(await inspectDocx(bytes)),
	xlsx: async (bytes) =>
		(await readXlsxRange(bytes, 0, 'A1:B1')).cells.map(({ value }) => value).join(' | '),
	pptx: async (bytes) => {
		const { slides } = await inspectPresentationText(bytes);
		return `${slides.length} slides ${JSON.stringify(slides)}`;
	},
	vsdx: async (bytes) => JSON.stringify(await parseVsdx(bytes)),
};
const localMark = (kind, value, slides) =>
	kind === 'pptx' ? new RegExp(`^${slides} slides`, 'u') : new RegExp(value, 'u');
/** The library's record: bytes, and the cloud version they are based on. */
const library = (kind) =>
	page.evaluate(async (wanted) => {
		const db = await new Promise((resolve, reject) => {
			const request = indexedDB.open('ooxml-suite-documents');
			request.onsuccess = () => resolve(request.result);
			request.onerror = () => reject(request.error);
		});
		try {
			const all = await new Promise((resolve, reject) => {
				const request = db.transaction('documents').objectStore('documents').getAll();
				request.onsuccess = () => resolve(request.result);
				request.onerror = () => reject(request.error);
			});
			const { bytes, cloud: at } = all.find((doc) => doc.kind === wanted && doc.cloud);
			return {
				bytes: Array.from(bytes),
				baseline: Array.from(at.baseline),
				eTag: at.file.eTag,
				pending: at.pending,
			};
		} finally {
			db.close();
		}
	}, kind);

try {
	await page.goto(`${base}/#/`);
	for (const kind of kinds) {
		const file = cloud.files.get(kind);
		await openCloud(kind);

		await changeRemotely(file, kind);
		await expect.poll(shown[kind], LIVE).toMatch(remoteMark(kind));
		await expect(state).toHaveText('Saved to OneDrive');
		await expect
			.poll(async () => (await library(kind)).eTag, LIVE)
			.toBe(`"revision-${file.revision}"`);
		assert.equal(cloud.writes.includes(kind), false, 'receiving writes nothing');
		console.log(`${kind}: a change by somebody else appears in the open document`);

		await edit(kind, 'Typed live');
		await expect.poll(() => cloud.writes.filter((id) => id === kind).length, LIVE).toBe(1);
		await expect(state).toHaveText('Saved to OneDrive');
		const saved = await stored[kind](file.bytes);
		assert.match(saved, localMark(kind, 'Typed live', 2));
		assert.match(saved, remoteMark(kind));
		console.log(`${kind}: an edit is saved without File > Save, beside theirs`);

		file.locked = true;
		await edit(kind, 'While locked');
		await expect(state).toContainText('waiting to save to OneDrive', LIVE);
		const kept = await library(kind);
		assert.equal(kept.pending, true);
		assert.match(
			await stored[kind](new Uint8Array(kept.bytes)),
			localMark(kind, 'While locked', 3),
		);
		assert.deepEqual(Buffer.from(kept.baseline), file.bytes, 'the version the edits are based on');
		file.locked = false;
		await expect
			.poll(async () => stored[kind](file.bytes), { timeout: 60_000 })
			.toMatch(localMark(kind, 'While locked', 3));
		await expect(state).toHaveText('Saved to OneDrive');
		console.log(`${kind}: edits wait on this device while the file is locked`);

		const writes = cloud.writes.length;
		await page.waitForTimeout(12_000);
		assert.equal(cloud.writes.length, writes, 'nothing is saved again without an edit');
		await expect(page.locator('office-ui-save-conflict')).toHaveCount(0);
	}
	assert.deepEqual(errors, []);
	console.log('Live changes work in the Office app');
} finally {
	await browser.close();
}
