import assert from 'node:assert/strict';
import { test } from 'node:test';
import { inspectReportPdf } from './bench-docx-pdf.mjs';

function reportReader() {
	const cover = {
		width: 612,
		height: 792,
		spans: [{ text: 'Greywharf tidal energy pilot' }],
		images: [],
		links: [],
		notes: [],
	};
	const conclusions = {
		width: 792,
		height: 612,
		spans: [{ text: 'The array' }, { text: 'delivered' }],
		images: [{}],
		links: [{ uri: 'https://saltmarsh.example/greywharf' }],
		notes: [],
	};
	const pages = [cover, conclusions];
	return {
		conclusions,
		tagged: true,
		info: { title: 'Greywharf tidal energy pilot: technical report' },
		pageCount: pages.length,
		outline: [{}],
		page: async (index) => pages[index],
	};
}

test('counts work from a reopened PDF and catches dropped pages', async () => {
	const reader = reportReader();
	assert.deepEqual(await inspectReportPdf(reader, 2), {
		pages: 2,
		landscapePages: 1,
		imageCount: 1,
		textSpans: 3,
		outlineEntries: 1,
		readerNotes: [],
	});
	await assert.rejects(inspectReportPdf(reader, 3), /disagree on page count/u);
});

test('rejects a PDF whose conclusions text is invisible', async () => {
	const reader = reportReader();
	reader.conclusions.spans[0].invisible = true;
	await assert.rejects(inspectReportPdf(reader, 2), /missing the conclusions body/u);
});

test('rejects an image-only or unlinked replacement for the report body', async () => {
	const reader = reportReader();
	reader.conclusions.links.length = 0;
	await assert.rejects(inspectReportPdf(reader, 2), /missing the dataset link/u);
	reader.conclusions.spans.length = 0;
	await assert.rejects(inspectReportPdf(reader, 2), /No visible body text/u);
});
