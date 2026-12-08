import assert from 'node:assert/strict';
import { spawnSync } from 'node:child_process';
import { test } from 'node:test';
import { fileURLToPath } from 'node:url';
import { verifyReportDownload } from './bench-docx-browser-pdf.mjs';

const script = fileURLToPath(new URL('./bench-docx-browser-pdf.mjs', import.meta.url));

test('invalid runs stop before building the production suite', () => {
	for (const value of ['0', '1e1', '31']) {
		const result = spawnSync(process.execPath, [script, '--runs', value], { encoding: 'utf8' });
		assert.equal(result.status, 1);
		assert.match(result.stderr, /--runs must be an integer/u);
	}
});

test('checks browser PDF downloads and fingerprints visible text and image content', async () => {
	const pages = [
		{
			spans: [{ text: 'Greywharf tidal energy pilot' }],
			width: 612,
			height: 792,
			images: [],
			links: [],
			notes: [],
		},
		{
			spans: [{ text: 'The array delivered' }, { text: 'Original note' }],
			width: 792,
			height: 612,
			images: [{ data: new Uint8Array([1]) }],
			links: [{ uri: 'https://saltmarsh.example/greywharf' }],
			notes: [],
		},
	];
	const reader = {
		tagged: true,
		info: { title: 'Greywharf tidal energy pilot' },
		outline: [],
		get pageCount() {
			return pages.length;
		},
		page: async (index) => pages[index],
	};
	const original = await verifyReportDownload(reader);
	assert.equal(original.pages, 2);
	assert.equal(original.landscapePages, 1);
	assert.equal(original.imageCount, 1);
	pages[1].spans[1].text = 'Changed note';
	const changed = await verifyReportDownload(reader);
	assert.notEqual(changed.semanticSha256, original.semanticSha256);
	pages[1].images[0].data[0] = 2;
	assert.notEqual((await verifyReportDownload(reader)).semanticSha256, changed.semanticSha256);
	pages.pop();
	await assert.rejects(verifyReportDownload(reader), /lost the report body/u);
});
