import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import { loadDocx } from '../index';
import { openPdf } from '../../pdf/index';
import { exportDocxPdf } from '../pdf-export/export-pdf';
import { createFakeMeasurer, layoutDocumentModel } from './index';
import { WORD_NS } from '../xml';

const measurer = createFakeMeasurer();
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

async function open(body: string) {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${WORD_NS}"><w:body>${body}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>`,
	);
	return (await loadDocx(await zip.generateAsync({ type: 'uint8array' }))).model;
}

/** The words of the first line of a laid-out document, left to right as they are drawn. */
function drawnWords(model: Awaited<ReturnType<typeof open>>) {
	const block = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
	if (block.kind !== 'paragraph') throw new Error('paragraph expected');
	return block.lines[0]!.fragments.filter((fragment) => fragment.text.trim())
		.sort((a, b) => a.xPx - b.xPx)
		.map((fragment) => ({ text: fragment.text.trim(), direction: fragment.bidiDirection }));
}

// Runs are reordered by the Unicode bidirectional algorithm in Print Layout (paragraph-fragments.ts),
// including the embeddings and overrides of `w:dir` and `w:bdo`, and the PDF export draws that order.
describe('bidirectional run order', () => {
	const hebrew = ['\u05d0\u05d1\u05d2', '\u05d3\u05d4\u05d5'] as const;

	it('puts right-to-left words of a left-to-right paragraph in reading order from the right', async () => {
		const model = await open(`<w:p>${run(`one ${hebrew[0]} ${hebrew[1]} two`)}</w:p>`);
		expect(drawnWords(model).map((word) => word.text)).toEqual([
			'one',
			hebrew[1],
			hebrew[0],
			'two',
		]);
	});

	it('reverses Latin text inside a w:bdo right-to-left override', async () => {
		const model = await open(
			`<w:p>${run('x ')}<w:bdo w:val="rtl">${run('abc def')}</w:bdo>${run(' y')}</w:p>`,
		);
		expect(drawnWords(model).map((word) => word.text)).toEqual(['x', 'def', 'abc', 'y']);
	});

	it('embeds a right-to-left w:dir run among left-to-right text', async () => {
		const model = await open(
			`<w:p>${run('go ')}<w:dir w:val="rtl">${run(`${hebrew[0]} ${hebrew[1]}`)}</w:dir>${run(' end')}</w:p>`,
		);
		expect(drawnWords(model).map((word) => word.text)).toEqual(['go', hebrew[1], hebrew[0], 'end']);
	});

	it('draws a w:bdo override in the PDF export', async () => {
		const model = await open(
			`<w:p>${run('x ')}<w:bdo w:val="rtl">${run('abc def')}</w:bdo>${run(' y')}</w:p>`,
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const page = await (await openPdf(bytes)).page(0);
		// The override puts the words in right-to-left order and draws each one as its mirrored glyphs.
		expect(
			page.spans
				.map((span) => span.text.trim())
				.filter(Boolean)
				.join(' '),
		).toBe('x fed cba y');
	});
});
