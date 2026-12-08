import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import { createHash } from 'node:crypto';
import { readFileSync } from 'node:fs';
import { availableParallelism, cpus, release } from 'node:os';
import { pathToFileURL } from 'node:url';
import { parseArgs } from 'node:util';
import { summarizeTimings, time } from './benchmark-timing.mjs';

const ROOT = new URL('../../', import.meta.url);
const DOCX = new URL('src/core/dist/docx/index.mjs', ROOT);
const EXPORT = new URL('src/core/dist/docx/pdf-export/index.mjs', ROOT);
const PDF = new URL('src/core/dist/pdf/index.mjs', ROOT);
const FIXTURE = 'samples/docx/technical-report.docx';
const FIXTURE_SHA256 = '708268a3bd8dbf65580d904bdfaefb8adb938df15691c31a4df201c9ea0cc293';
export const REPORT_TITLE = 'Greywharf tidal energy pilot';
const DATA_LINK = 'https://saltmarsh.example/greywharf';
const OPTIONS = { now: new Date('2000-01-01T12:00:00Z'), shortDateFormat: 'yyyy-MM-dd' };
const sha256 = (bytes) => createHash('sha256').update(bytes).digest('hex');

const pageText = ({ spans }) =>
	spans
		.filter(({ artifact, invisible }) => !artifact && !invisible)
		.map(({ text }) => text)
		.join(' ')
		.replace(/\s+/gu, ' ')
		.trim();

export async function inspectReportPdf(reader, expectedPageCount) {
	assert.ok(reader.tagged, 'The PDF is missing structure tags');
	assert.ok(reader.info.title?.startsWith(REPORT_TITLE), 'The document title did not round-trip');
	if (expectedPageCount !== undefined)
		assert.equal(
			reader.pageCount,
			expectedPageCount,
			'The PDF report and file disagree on page count',
		);
	assert.ok(reader.pageCount > 1, 'The PDF lost the report body');
	const pages = [];
	for (let index = 0; index < reader.pageCount; index++) {
		const page = await reader.page(index);
		assert.ok(pageText(page), 'No visible body text on page ' + (index + 1));
		pages.push(page);
	}
	assert.ok(pageText(pages[0]).includes(REPORT_TITLE), 'The PDF is missing the cover heading');
	const body = pages.slice(1).map(pageText).join(' ');
	assert.ok(body.includes('The array delivered'), 'The PDF is missing the conclusions body');
	assert.ok(
		pages.some(({ links }) => links.some(({ uri }) => uri === DATA_LINK)),
		'The PDF is missing the dataset link',
	);
	const landscapePages = pages.filter(({ width, height }) => width > height).length;
	const imageCount = pages.reduce((count, { images }) => count + images.length, 0);
	assert.ok(landscapePages > 0, 'The PDF lost the landscape section');
	assert.ok(imageCount > 0, 'The PDF lost the report pictures');
	return {
		pages: pages.length,
		landscapePages,
		imageCount,
		textSpans: pages.reduce((count, { spans }) => count + spans.length, 0),
		outlineEntries: reader.outline.length,
		readerNotes: [...new Set(pages.flatMap(({ notes }) => notes))],
	};
}

async function benchmark({ loadDocx }, { exportDocxPdf }, { openPdf }, input, runs) {
	const measures = { open: [], export: [], openAndExport: [] };
	let fingerprint;
	for (let sample = 0; sample <= runs; sample++) {
		const measure = (phase, operation) => time(operation, sample ? measures[phase] : undefined);
		const { bytes, report } = await measure('openAndExport', async () => {
			const { model, media } = await measure('open', () => loadDocx(input));
			return measure('export', () => exportDocxPdf(model, { ...OPTIONS, media }));
		});
		const result = {
			...(await inspectReportPdf(await openPdf(bytes), report.pages)),
			bytes: bytes.byteLength,
			sha256: sha256(bytes),
			omitted: report.omitted,
			missingCharacters: report.missingCharacters,
			writerNotes: report.notes,
		};
		if (fingerprint)
			assert.deepEqual(result, fingerprint, 'The exported PDF changed across samples');
		fingerprint = result;
	}
	return { runs, warmups: 1, output: fingerprint, timing: summarizeTimings(measures) };
}

export function readTechnicalReportFixture() {
	const input = readFileSync(new URL(FIXTURE, ROOT));
	assert.equal(sha256(input), FIXTURE_SHA256, 'The benchmark fixture changed');
	return { input, info: { path: FIXTURE, bytes: input.byteLength, sha256: FIXTURE_SHA256 } };
}

async function main() {
	const { values } = parseArgs({ options: { runs: { type: 'string', default: '5' } } });
	const runs = Number(values.runs);
	if (!/^[1-9]\d*$/u.test(values.runs) || runs > 50)
		throw new RangeError('--runs must be an integer between 1 and 50');
	const { input, info: fixture } = readTechnicalReportFixture();
	const revision = execFileSync('git', ['rev-parse', 'HEAD'], {
		cwd: ROOT,
		encoding: 'utf8',
	}).trim();
	const [docx, writer, reader] = await Promise.all(
		[DOCX, EXPORT, PDF].map(({ href }) => import(href)),
	);
	const result = await benchmark(docx, writer, reader, input, runs);
	console.log(
		JSON.stringify(
			{
				benchmark: 'docx-technical-report-pdf-v1',
				revision,
				metadata: {
					node: process.version,
					zlib: process.versions.zlib,
					platform: process.platform,
					osRelease: release(),
					arch: process.arch,
					cpu: cpus()[0]?.model,
					logicalCpus: availableParallelism(),
					lockfileSha256: sha256(readFileSync(new URL('bun.lock', ROOT))),
					docxEntrySha256: sha256(readFileSync(DOCX)),
					pdfExportEntrySha256: sha256(readFileSync(EXPORT)),
					pdfEntrySha256: sha256(readFileSync(PDF)),
				},
				fixture,
				...result,
			},
			null,
			2,
		),
	);
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) await main();
