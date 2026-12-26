import { expect, test, type Page } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import JSZip from 'jszip';
import { clickInEditor, reveal } from './helpers';

/** Two editors of one document in the page, with what went wrong in either. */
async function open(page: Page, mode: string) {
	const errors: string[] = [];
	await page.exposeFunction('sharedError', (message: string) => errors.push(message));
	await page.addInitScript(() =>
		document.addEventListener('document-error', (event) => {
			void (window as unknown as { sharedError(message: string): Promise<void> }).sharedError(
				(event as CustomEvent<Error>).detail.message,
			);
		}),
	);
	page.on('pageerror', (error) => errors.push(error.message));
	await page.goto(`/collaboration.html?mode=${mode}`);
	const [a, b] = [page.locator('#peer-a docx-editor'), page.locator('#peer-b docx-editor')];
	for (const peer of [a, b])
		await expect(peer.locator('.dve-paper > .ProseMirror')).toContainText('Shared document');
	await expect(page.locator('#collaboration-status')).toContainText('Synced');
	const button = (name: string) => page.getByRole('button', { name, exact: true }).click();
	return {
		a,
		b,
		errors,
		pause: () => button('Pause delivery'),
		resume: () => button('Resume delivery'),
	};
}
const part = async (peer: ReturnType<Page['locator']>, name: RegExp) => {
	const bytes = await peer.evaluate(async (element) =>
		Array.from(await (element as DocxEditorElement).saveBytes()),
	);
	const zip = await JSZip.loadAsync(new Uint8Array(bytes));
	return zip.file(name)[0]!.async('string');
};
const textIn = (xml: string) =>
	[...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)</g)].map((match) => match[1]).join('');

for (const mode of ['steps', 'yjs']) {
	test(`${mode}: two people type in one header at once and keep both`, async ({ page }) => {
		const { a, b, errors, pause, resume } = await open(page, mode);
		const slot = '.dve-header [data-slot=default]';
		await a.locator('.dve-paper > .ProseMirror').click();
		await a.getByRole('tab', { name: 'Insert', exact: true }).click();
		const header = a.getByRole('combobox', { name: 'Header', exact: true });
		await reveal(a, header);
		await header.selectOption('blank');
		await a.locator(slot).dblclick();
		await expect(a.locator(`${slot} .ProseMirror`)).toBeFocused();
		await page.keyboard.type('middle');
		await expect(b.locator(slot)).toContainText('middle');
		await pause();
		// The button took the focus, which closed the header.
		await a.locator(slot).dblclick();
		await expect(a.locator(`${slot} .ProseMirror`)).toBeFocused();
		await page.keyboard.press('Home');
		await page.keyboard.type('Ada ');
		await b.locator(slot).dblclick();
		await expect(b.locator(`${slot} .ProseMirror`)).toBeFocused();
		await page.keyboard.press('End');
		await page.keyboard.type(' Bob');
		await resume();
		for (const peer of [a, b]) await expect(peer.locator(slot)).toContainText('Ada middle Bob');
		// The button took the focus again: one of them goes on after the other's words.
		await a.locator(slot).dblclick();
		await expect(a.locator(`${slot} .ProseMirror`)).toBeFocused();
		await page.keyboard.press('End');
		await page.keyboard.type('!');
		for (const peer of [a, b]) await expect(peer.locator(slot)).toContainText('Ada middle Bob!');
		for (const peer of [a, b])
			expect(textIn(await part(peer, /^word\/header.*\.xml$/))).toBe('Ada middle Bob!');
		expect(errors).toEqual([]);
	});

	test(`${mode}: a column of one and a row of the other fit`, async ({ page }) => {
		const { a, b, errors, pause, resume } = await open(page, mode);
		await clickInEditor(a.locator('.dve-paper > .ProseMirror'));
		await page.keyboard.press('Control+End');
		await a.locator('[role="tab"][data-tab="insert"]').click();
		const insert = a.getByRole('button', { name: 'Insert table', exact: true });
		await reveal(a, insert);
		await insert.click();
		await a.locator('.table-picker [role="gridcell"][data-rows="2"][data-columns="2"]').click();
		const cells = (peer: typeof a) => peer.locator('.dve-paper > .ProseMirror table td');
		const layout = async (peer: typeof a, name: string) => {
			await peer.getByRole('tab', { name: 'Table Layout', exact: true }).click();
			const command = peer.getByRole('button', { name, exact: true });
			await reveal(peer, command);
			await command.click();
		};
		await expect(cells(b)).toHaveCount(4);
		await cells(a).first().click();
		await page.keyboard.type('one');
		await expect(cells(b).first()).toContainText('one');
		await pause();
		await cells(a).first().click();
		await layout(a, 'Insert column right');
		await cells(b).nth(3).click();
		await page.keyboard.type('typed');
		await layout(b, 'Insert row below');
		await resume();
		for (const peer of [a, b]) {
			await expect(cells(peer)).toHaveCount(9);
			await expect(cells(peer).first()).toContainText('one');
			await expect(cells(peer).nth(5)).toContainText('typed');
			const xml = await part(peer, /^word\/document\.xml$/);
			expect(xml.match(/<w:tr[ >]/g)).toHaveLength(3);
			expect(xml.match(/<w:tc[ >]/g)).toHaveLength(9);
			expect(xml.match(/<w:gridCol /g)).toHaveLength(3);
		}
		expect(errors).toEqual([]);
	});
}
