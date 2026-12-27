import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
import { fileCommand } from '../suite/suite-check-init.mjs';
const require = createRequire(new URL('../../e2e/docx/package.json', import.meta.url));
const { expect } = require('@playwright/test');

/** A storage that opens files by reference only, so the suite shows its link dialog. */
function installStorage() {
	globalThis.ooxmlSkipStart = true;
	const file = (revision) => ({
		key: 'report',
		revision,
		eTag: `v${revision}`,
		name: 'Linked.docx',
		kind: 'docx',
		access: 'write',
	});
	const read = async () => {
		const response = await fetch('/linked-files/report');
		return {
			file: file(Number(response.headers.get('x-revision'))),
			bytes: new Uint8Array(await response.arrayBuffer()),
		};
	};
	/** What a host may do in `open` or `getAccessToken`: ask in a dialog of its own. */
	const ask = () =>
		new Promise((resolve) => {
			const dialog = document.createElement('dialog');
			dialog.id = 'host-dialog';
			dialog.innerHTML = '<button id="host-one">One</button><button id="host-two">Two</button>';
			dialog.addEventListener('close', () => {
				dialog.remove();
				resolve();
			});
			document.body.append(dialog);
			dialog.showModal();
		});
	globalThis.ooxmlCloudOptions = {
		id: 'linked',
		label: 'Linked Files',
		keyOf: (value) => value.key,
		serializeFile: (value) => ({ ...value }),
		client: {
			async open(reference) {
				if (reference === 'ask') await ask();
				if (reference === 'wait') await new Promise((resolve) => (globalThis.goOn = resolve));
				return read();
			},
			read,
			save: async () => {
				throw new Error('offline');
			},
		},
		merge: false,
	};
}

const focused = (page) =>
	page.evaluate(() => {
		let active = document.activeElement;
		while (active?.shadowRoot?.activeElement) active = active.shadowRoot.activeElement;
		return active?.dataset.stale ?? active?.id ?? '';
	});

async function tabStops(page, count) {
	const stops = [];
	for (let i = 0; i < count; i++) {
		await page.keyboard.press('Tab');
		stops.push(await focused(page));
	}
	return stops;
}

/** The dialog's code cannot be loaded, then is slow: one dialog, and a click works again. */
async function checkSlowCode({ page, opener, dialog }) {
	let answer = (route) => route.abort();
	await page.route('**/*.js', (route) => answer(route));
	await opener.click();
	await expect(page.locator('#workspace-errors')).toContainText('Could not load part of the app');
	await expect(dialog).toHaveCount(0);
	answer = async (route) => {
		await new Promise((resolve) => setTimeout(resolve, 400));
		await route.continue();
	};
	await opener.click();
	await opener.click();
	await expect(dialog.first()).toBeAttached();
	await page.waitForTimeout(500);
	await expect(dialog).toHaveCount(1);
	await expect(page.locator('#onedrive-link')).toBeFocused();
	await page.keyboard.press('Escape');
	await expect(dialog).toHaveCount(0);
	// With the code there, the second click of a double click lands on the dialog's backdrop.
	await opener.dblclick();
	await page.waitForTimeout(200);
	await expect(dialog).toHaveCount(1);
}

/** Focus stays in the dialog while a file opens, and "/" does not reach the page behind. */
async function checkWaiting({ page, dialog, openLink }) {
	await openLink('wait', () => page.locator('#onedrive-open-submit').click());
	assert.equal(await focused(page), 'onedrive-open-submit');
	await page.keyboard.press('/');
	assert.equal(await focused(page), 'onedrive-open-submit');
	await dialog.evaluate((element) => element.shadowRoot.activeElement.blur());
	await page.keyboard.press('/');
	assert.notEqual(await focused(page), 'search');
	await page.keyboard.press('Escape');
	await expect(dialog).toHaveCount(0);
}

/** A native dialog of the host keeps its keys, and its Escape leaves the link dialog alone. */
async function checkHostDialog({ page, editor, openLink }) {
	await openLink('ask');
	await expect(page.locator('#host-dialog')).toBeVisible();
	const stops = await tabStops(page, 3);
	assert.ok(stops.includes('host-one') && stops.includes('host-two'), `Tab reached ${stops}`);
	await page.keyboard.press('Escape');
	await expect(page.locator('#host-dialog')).toHaveCount(0);
	await expect(editor).toBeVisible();
}

/** Edits on this device that the storage never got, and a newer version there. */
async function openWithPendingEdits({ page, editor, question, openLink, publish }) {
	await openLink('report');
	// Until the file is in, the editor shows an empty page, and what is typed there is replaced.
	await expect(page.locator('#save-state')).toHaveText('Saved to Linked Files');
	await editor.locator('[contenteditable=true]').first().click();
	await page.keyboard.press('Control+End');
	await page.keyboard.type(' Kept on this device.');
	await fileCommand(page, 'save');
	await expect(page.locator('#save-state')).toContainText('save pending');
	publish();
	await openLink('report');
	await expect(question).toBeVisible();
}

async function checkQuestion(suite) {
	const { page, dialog, editor, question } = suite;
	await openWithPendingEdits(suite);
	const stops = await tabStops(page, 4);
	assert.ok(stops.includes('keep') && stops.includes('latest'), `Tab reached ${stops}`);
	await page.keyboard.press('Escape');
	await expect(question).toBeHidden();
	await expect(dialog).toHaveCount(0);
	await expect(editor).toContainText('Kept on this device.');
}

/** Once the file has arrived, closing the link dialog does not lose it. */
async function checkLateAnswer(suite) {
	const { dialog, editor, question } = suite;
	await openWithPendingEdits(suite);
	await dialog.evaluate((element) => element.close());
	await expect(dialog).toHaveCount(0);
	await question.getByRole('button', { name: 'Open the Linked Files version' }).click();
	await expect(editor).toBeVisible();
	await expect(editor).not.toContainText('Kept on this device.');
}

const LINK_DIALOG_CHECKS = {
	checkSlowCode,
	checkWaiting,
	checkHostDialog,
	checkQuestion,
	checkLateAnswer,
};

async function run(check, { browser, base, bytes }) {
	const context = await browser.newContext({ serviceWorkers: 'block' });
	let revision = 1;
	await context.route('**/linked-files/report', (route) =>
		route.fulfill({
			status: 200,
			headers: { 'x-revision': String(revision) },
			body: Buffer.from(bytes),
		}),
	);
	await context.addInitScript(installStorage);
	const page = await context.newPage();
	const opener = page.locator('#open-onedrive');
	try {
		await page.goto(`${base}/#/`);
		await expect(opener).toBeVisible();
		await check({
			page,
			opener,
			dialog: page.locator('office-ui-cloud-link'),
			question: page.locator('#onedrive-stale'),
			editor: page.locator('.document-host:not([hidden]) docx-editor'),
			publish: () => revision++,
			async openLink(reference, submit = () => page.keyboard.press('Enter')) {
				await page.locator('#rail [data-home]').click();
				await opener.click();
				await page.locator('#onedrive-link').fill(reference);
				await submit();
			},
		});
	} finally {
		await context.close();
	}
}

/** The link dialog beside what can happen around it: slow code, other dialogs, a late answer. */
export async function checkLinkDialog(options) {
	const failures = [];
	for (const [name, check] of Object.entries(LINK_DIALOG_CHECKS))
		await run(check, options).catch((cause) => failures.push(new Error(name, { cause })));
	if (failures.length) throw new AggregateError(failures, 'The link dialog failed its checks');
	console.log('Link dialog: slow code, native dialogs on top, "/" and a late answer passed');
}
