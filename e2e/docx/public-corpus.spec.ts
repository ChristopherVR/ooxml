import { createHash } from 'node:crypto';
import { mkdir, readFile, writeFile } from 'node:fs/promises';
import { dirname, join, resolve } from 'node:path';
import { expect, test, type Download, type Page } from '@playwright/test';
import type { DocxEditorElement } from '../../viewers/docx/packages/web-component/src';
import { fileInput, newDocument, reopenDocument } from './helpers';

const pinnedManifest = new URL('../../scripts/docx-corpus/sample.json', import.meta.url);
const sha256 = /^[a-f0-9]{64}$/;

async function corpusFonts(manifestPath: string) {
	const manifestBytes = await readFile(manifestPath);
	const entries: unknown = JSON.parse(manifestBytes.toString('utf8'));
	if (!Array.isArray(entries) || !entries.length)
		throw new Error('The corpus font manifest needs a nonempty array.');
	const files = await Promise.all(
		entries.map(async (entry: unknown) => {
			if (
				!entry ||
				typeof entry !== 'object' ||
				!('file' in entry) ||
				typeof entry.file !== 'string' ||
				!('family' in entry) ||
				typeof entry.family !== 'string' ||
				!entry.family.trim() ||
				('bold' in entry && typeof entry.bold !== 'boolean') ||
				('italic' in entry && typeof entry.italic !== 'boolean')
			)
				throw new Error('Each corpus font needs a family and a file.');
			const data = await readFile(resolve(dirname(manifestPath), entry.file));
			return {
				family: entry.family,
				bold: 'bold' in entry && entry.bold === true,
				italic: 'italic' in entry && entry.italic === true,
				sha256: createHash('sha256').update(data).digest('hex'),
				data,
			};
		}),
	);
	const digest = createHash('sha256').update(manifestBytes);
	for (const file of files) digest.update(Buffer.from(file.sha256, 'hex'));
	return { files, sha256: digest.digest('hex') };
}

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
		const label = 'path' in entry && typeof entry.path === 'string' ? entry.path : 'superdoc';
		const expectedLoadError = 'expectedLoadError' in entry ? entry.expectedLoadError : undefined;
		if (
			expectedLoadError !== undefined &&
			(typeof expectedLoadError !== 'string' || !expectedLoadError.trim())
		)
			throw new Error('An expected load error must be a nonempty message.');
		return { id: entry.id, sha256: entry.sha256, label, expectedLoadError };
	});
	if (new Set(documents.map((entry) => entry.id)).size !== documents.length)
		throw new Error('The corpus has duplicate document IDs.');
	const fontManifest = process.env.OOXML_DOCX_CORPUS_FONTS;
	const fonts = fontManifest ? await corpusFonts(fontManifest) : undefined;
	return { cache, output, documents: documents.slice(0, limit), fonts };
}

const options = await corpusOptions();
test.describe.configure({ mode: 'parallel', timeout: 120_000 });
test.use({ serviceWorkers: 'block' });

type Capture =
	| { kind: 'exported'; pages: number; download: Download }
	| { kind: 'rejected'; loadError: string };

async function captureDocument(input: {
	page: Page;
	baseURL: string | undefined;
	name: string;
	bytes: Buffer;
	expectedLoadError?: string | undefined;
	fonts?: Awaited<ReturnType<typeof corpusFonts>>['files'] | undefined;
}): Promise<Capture> {
	const { page, baseURL, name, bytes, expectedLoadError } = input;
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
	const editor = page.locator('docx-editor');
	const fonts = input.fonts;
	if (fonts && !expectedLoadError) {
		const fontPath = '/__word-corpus-fonts/';
		await page.route(`${origin}${fontPath}*`, async (route) => {
			const index = Number(new URL(route.request().url()).pathname.slice(fontPath.length));
			const font = fonts[index];
			if (font) await route.fulfill({ contentType: 'application/octet-stream', body: font.data });
			else await route.fulfill({ status: 404 });
		});
		await newDocument(page);
		const faces = fonts.map(({ family, bold, italic }, index) => ({
			family,
			bold,
			italic,
			path: `${fontPath}${index}`,
		}));
		await editor.evaluate(async (element, provided) => {
			(element as DocxEditorElement).fonts = await Promise.all(
				provided.map(async ({ path, ...face }) => {
					const response = await fetch(path);
					if (!response.ok) throw new Error(`Could not read the corpus font ${face.family}.`);
					return { ...face, data: new Uint8Array(await response.arrayBuffer()) };
				}),
			);
		}, faces);
	}
	if (expectedLoadError) {
		await (
			await fileInput(page)
		).setInputFiles({
			name,
			mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
			buffer: bytes,
		});
		await expect(page.getByRole('alert')).toHaveText(expectedLoadError);
		expect(errors).toEqual([]);
		return { kind: 'rejected', loadError: expectedLoadError };
	}
	// Large corpus documents can take several seconds to mount on a shared runner.
	await reopenDocument(page, name, bytes, 30_000);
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
	return { kind: 'exported', pages, download };
}

if (options) {
	for (const entry of options.documents) {
		test(`public corpus ${entry.label} ${entry.id}`, async ({ page, baseURL }) => {
			const name = `${entry.id}.docx`;
			const bytes = await readFile(join(options.cache, 'documents', name));
			expect(createHash('sha256').update(bytes).digest('hex')).toBe(entry.sha256);
			const captured = await captureDocument({
				page,
				baseURL,
				name,
				bytes,
				expectedLoadError: entry.expectedLoadError,
				fonts: options.fonts?.files,
			});
			await mkdir(options.output, { recursive: true });
			if (captured.kind === 'exported')
				await captured.download.saveAs(join(options.output, `${entry.id}.pdf`));
			const facts =
				captured.kind === 'exported'
					? { pages: captured.pages }
					: { loadError: captured.loadError };
			await writeFile(
				join(options.output, `${entry.id}.json`),
				JSON.stringify({
					...facts,
					sourceSha256: entry.sha256,
					fontsSha256: options.fonts?.sha256,
				}),
			);
		});
	}
} else {
	test('opens a local DOCX, counts its pages, and downloads the PDF', async ({ page, baseURL }) => {
		const name = '01-headings-styles.docx';
		const bytes = await readFile(
			new URL(`../../src/core/docx/__fixtures__/word-corpus/${name}`, import.meta.url),
		);
		const captured = await captureDocument({ page, baseURL, name, bytes });
		if (captured.kind !== 'exported') throw new Error('The smoke document must export.');
		const { pages, download } = captured;
		expect(pages).toBe(1);
		const pdf = await readFile(await download.path());
		expect(pdf.toString('ascii', 0, 5)).toBe('%PDF-');
	});
}
