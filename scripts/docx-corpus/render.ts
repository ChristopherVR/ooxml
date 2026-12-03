import { createHash } from 'node:crypto';
import { readFile, writeFile } from 'node:fs/promises';
import { basename, dirname, resolve } from 'node:path';
import { loadDocx } from '../../src/core/docx';
import { exportDocxPdf, type PdfFontFile } from '../../src/core/docx/pdf-export';
const [input, output, sha256, fontManifest, clock, shortDateFormat] = process.argv.slice(2);
if (!input || !output || !sha256 || !/^[a-f0-9]{64}$/.test(sha256))
	throw new Error(
		'Usage: bun render.ts INPUT.docx OUTPUT.pdf SHA256 [FONT_MANIFEST.json] [CLOCK] [SHORT_DATE_FORMAT]',
	);
const now = new Date(clock || '2026-01-01T00:00:00Z');
if (!Number.isFinite(now.getTime())) throw new Error('CLOCK must be an ISO date and time.');

const packageBytes = await readFile(input);
if (createHash('sha256').update(packageBytes).digest('hex') !== sha256)
	throw new Error('DOCX content does not match the pinned digest.');

async function readFonts(file: string): Promise<PdfFontFile[]> {
	const manifest: unknown = JSON.parse(await readFile(file, 'utf8'));
	if (!Array.isArray(manifest)) throw new Error('The font manifest needs an array of font faces.');
	return Promise.all(
		manifest.map(async (entry: unknown) => {
			if (
				!entry ||
				typeof entry !== 'object' ||
				!('file' in entry) ||
				typeof entry.file !== 'string' ||
				!('family' in entry) ||
				typeof entry.family !== 'string'
			)
				throw new Error('Each font face needs a file and a family.');
			return {
				data: await readFile(resolve(dirname(file), entry.file)),
				family: entry.family,
				bold: 'bold' in entry && entry.bold === true,
				italic: 'italic' in entry && entry.italic === true,
			};
		}),
	);
}
const fonts = fontManifest ? await readFonts(fontManifest) : [];
const doc = await loadDocx(packageBytes).catch((error: unknown) => {
	if (!(error instanceof Error)) throw error;
	console.error(JSON.stringify({ loadError: error.message }));
	process.exit(2);
});
const { bytes } = await exportDocxPdf(doc.model, {
	fonts,
	...(doc.media && { media: doc.media }),
	now,
	...(shortDateFormat ? { shortDateFormat } : {}),
});
await writeFile(output, bytes);
console.log(basename(output));
