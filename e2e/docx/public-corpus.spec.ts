import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { join } from 'node:path';
import { expect, test, type Page } from '@playwright/test';
import { reopenDocument } from './helpers';

const pinnedManifest = new URL('../../scripts/docx-corpus/sample.json', import.meta.url);
const sha256 = /^[a-f0-9]{64}$/;

async function corpusOptions() {
	const cache = process.env.OOXML_DOCX_CORPUS_CACHE;
	const output = process.env.OOXML_DOCX_CORPUS_VIEWER_OUTPUT;
	if (!output) return undefined;
	if (!cache) throw new Error('Set OOXML_DOCX_CORPUS_CACHE to the DOCX corpus cache.');

	const limitSetting = process.env.OOXML_DOCX_CORPUS_LIMIT;
	const limit = limitSetting === undefined ? undefined : Number(limitSetting);
	if (limit !== undefined && (!Number.isSafeInteger(limit) || limit < 1))
		throw new Error('OOXML_DOCX_CORPUS_LIMIT must be a positive integer.');
	const manifest: unknown = JSON.parse(
		await readFile(process.env.OOXML_DOCX_CORPUS_MANIFEST ?? pinnedManifest, 'utf8'),
	);
	if (
		!manifest ||
		typeof manifest !== 'object' ||
		!('documents' in manifest) ||
		!Array.isArray(manifest.documents) ||
		!manifest.documents.length
	)
		throw new Error('The corpus manifest needs a nonempty documents array.');
	const documents = manifest.documents.map((entry: unknown) => {
		if (
			!entry ||
			typeof entry !== 'object' ||
			!('id' in entry) ||
			typeof entry.id !== 'string' ||
			!sha256.test(entry.id) ||
			!('sha256' in entry) ||
			typeof entry.sha256 !== 'string' ||
			!sha256.test(entry.sha256)
		)
			throw new Error('Each corpus document needs a SHA-256 ID and a pinned download SHA-256.');
		return { id: entry.id, sha256: entry.sha256 };
	});
	if (new Set(documents.map((entry) => entry.id)).size !== documents.length)
		throw new Error('The corpus has duplicate document IDs.');
	return { cache, output, documents: documents.slice(0, limit) };
}

const options = await corpusOptions();
test.describe.configure({ mode: 'parallel', timeout: 120_000 });
test.use({ serviceWorkers: 'block' });

async function captureDocument(input: {
	page: Page;
	baseURL: string | undefined;
	name: string;
	bytes: Buffer;
}) {
	const { page, baseURL, name, bytes } = input;
	if (!baseURL) throw new Error('The corpus needs a running Word demo.');
	const origin = new URL(baseURL).origin;
	await page
		.context()
		.route('**/*', (route) =>
			new URL(route.request().url()).origin === origin ? route.continue() : route.abort(),
		);
	const errors: string[] = [];
	page.on('pageerror', (error) => errors.push(error.message));
	await page.clock.setFixedTime(new Date('2026-01-01T00:00:00Z'));
	await page.goto('/?framework=vanilla');
	await reopenDocument(page, name, bytes);
	const editor = page.locator('docx-editor');
	await editor.getByRole('tab', { name: 'View', exact: true }).click();
	await editor.getByRole('button', { name: 'Print Layout', exact: true }).click();
	const sheets = editor.locator('.dve-canvas > .dve-print-pages .dve-print-page');
	await expect(sheets.first().locator('.dve-print-column').first()).toBeVisible();
	const pages = await sheets.count();

	await editor.locator('.dve-ribbon .file').click();
	await editor.locator('.dve-backstage .item', { hasText: 'Export' }).click();
	await editor
		.locator('.dve-backstage-content:not([hidden])')
		.getByRole('button', { name: 'Create PDF' })
		.click();
	const [download] = await Promise.all([
		page.waitForEvent('download'),
		editor.locator('.dve-pdf-options-dialog').getByRole('button', { name: 'Export' }).click(),
	]);
	expect(download.suggestedFilename()).toBe(name.replace(/\.docx$/, '.pdf'));
	expect(errors).toEqual([]);
	return { pages, download };
}

if (options) {
	for (const entry of options.documents) {
		test(`public corpus ${entry.id}`, async ({ page, baseURL }) => {
			const name = `${entry.id}.docx`;
			const bytes = await readFile(join(options.cache, 'documents', name));
			expect(createHash('sha256').update(bytes).digest('hex')).toBe(entry.sha256);
			const { pages, download } = await captureDocument({ page, baseURL, name, bytes });
			await mkdir(options.output, { recursive: true });
			await download.saveAs(join(options.output, `${entry.id}.pdf`));
			await writeFile(join(options.output, `${entry.id}.json`), JSON.stringify({ pages }));
		});
	}
} else {
	test('opens a local DOCX, counts its pages, and downloads the PDF', async ({ page, baseURL }) => {
		const name = '01-headings-styles.docx';
		const bytes = await readFile(
			new URL(`../../src/core/docx/__fixtures__/word-corpus/${name}`, import.meta.url),
		);
		const { pages, download } = await captureDocument({ page, baseURL, name, bytes });
		expect(pages).toBe(1);
		const pdf = await readFile(await download.path());
		expect(pdf.toString('ascii', 0, 5)).toBe('%PDF-');
	});
}
