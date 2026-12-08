import assert from 'node:assert/strict';
import { test } from 'node:test';
import { inspectKeynotePdf } from './bench-pptx-browser-pdf.mjs';

function keynoteReader() {
	const pages = Array.from({ length: 13 }, () => ({
		width: 960,
		height: 540,
		spans: [{ text: 'Slide content' }],
		images: [],
		notes: [],
	}));
	pages[2].spans = [{ text: 'Meet Aerie.' }];
	pages[2].images = [{ data: Uint8Array.of(1, 2, 3) }];
	pages[6].spans = [{ text: 'About half the error,' }, { text: 'at every lead time' }];
	return { pages, pageCount: pages.length, page: async (index) => pages[index] };
}

test('fingerprints all slide content from the exported PDF', async () => {
	const reader = keynoteReader();
	const original = await inspectKeynotePdf(reader);
	assert.equal(original.pages, 13);
	assert.equal(original.imageCount, 1);
	assert.match(original.semanticSha256, /^[a-f0-9]{64}$/u);
	assert.deepEqual(await inspectKeynotePdf(reader), original);
	reader.pages[11].spans[0].text = 'Other content';
	assert.notEqual((await inspectKeynotePdf(reader)).semanticSha256, original.semanticSha256);
});

test('rejects dropped slides, missing pictures and invisible body content', async () => {
	const reader = keynoteReader();
	await assert.rejects(inspectKeynotePdf({ ...reader, pageCount: 12 }), /lost slides/u);
	reader.pages[11].spans[0].invisible = true;
	await assert.rejects(inspectKeynotePdf(reader), /No searchable slide text on page 12/u);
	reader.pages[11].spans[0].invisible = false;
	reader.pages[2].images = [];
	await assert.rejects(inspectKeynotePdf(reader), /lost its pictures/u);
});

test('rejects an export that kept page count but lost the original titles or landscape layout', async () => {
	const reader = keynoteReader();
	reader.pages[2].spans[0].artifact = true;
	reader.pages[2].spans.push({ text: 'Unrelated slide heading' });
	await assert.rejects(inspectKeynotePdf(reader), /lost slide title: Meet Aerie/u);
	reader.pages[10].width = 540;
	await assert.rejects(inspectKeynotePdf(reader), /Expected a landscape slide on page 11/u);
});
