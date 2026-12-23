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

function firstLine(model: Awaited<ReturnType<typeof open>>) {
	const block = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
	if (block.kind !== 'paragraph') throw new Error('paragraph expected');
	return block.lines[0]!;
}

/** The words of the first line of a laid-out document, left to right as they are drawn. */
function drawnWords(model: Awaited<ReturnType<typeof open>>) {
	return firstLine(model)
		.fragments.filter((fragment) => fragment.text.trim())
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

	it('puts the numbers of a w:dir right-to-left run in its order after Latin text', async () => {
		const model = await open(`<w:p>${run('abc ')}<w:dir w:val="rtl">${run('12 34')}</w:dir></w:p>`);
		expect(drawnWords(model).map((word) => word.text)).toEqual(['abc', '34', '12']);
	});

	it('leaves a number of a left-to-right run in its place between right-to-left runs', async () => {
		const rtl = (text: string) =>
			`<w:r><w:rPr><w:rtl/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
		// "1 of 5" in a right-to-left language, then a phone number typed in runs of both directions.
		const pages = await open(
			`<w:p>${run('1 ')}${rtl(hebrew[0])}${run(' 5 ')}${rtl(hebrew[1])}</w:p>`,
		);
		expect(drawnWords(pages).map((word) => word.text)).toEqual(['1', hebrew[0], '5', hebrew[1]]);
		const phone = await open(
			`<w:p>${run('Tel. 0')}${rtl('5')}${run(' 37 ')}${rtl('5')}${run('7 69 ')}${rtl('04')}</w:p>`,
		);
		const drawn = [...firstLine(phone).fragments].sort((a, b) => a.xPx - b.xPx);
		expect(drawn.map(({ text }) => text).join('')).toBe('Tel. 05 37 57 69 04');
		// In one run with the words around it, the number is part of the right-to-left text.
		const single = await open(`<w:p>${run(`one ${hebrew[0]} 5 ${hebrew[1]}`)}</w:p>`);
		expect(drawnWords(single).map((word) => word.text)).toEqual(['one', hebrew[1], '5', hebrew[0]]);
	});

	it('splits a word where its direction changes, with the source of each part', async () => {
		const model = await open(`<w:p>${run(`(${hebrew[0]}) ab${hebrew[1]}, x`)}</w:p>`);
		const parts = [...firstLine(model).fragments].sort((a, b) => a.xPx - b.xPx);
		expect(parts.map(({ text }) => text).join('|')).toBe(
			`(|${hebrew[0]}|)| |ab|${hebrew[1]}|,| |x`,
		);
		expect(parts.map(({ sourceStart, sourceEnd }) => [sourceStart, sourceEnd])).toEqual([
			[0, 1],
			[1, 4],
			[4, 5],
			[5, 6],
			[6, 8],
			[8, 11],
			[11, 12],
			[12, 13],
			[13, 14],
		]);
		for (const [index, part] of parts.slice(1).entries())
			expect(part.xPx).toBeCloseTo(parts[index]!.xPx + parts[index]!.widthPx);
	});

	it('puts the full stop of a right-to-left sentence at its left, also after Latin text', async () => {
		const model = await open(`<w:p><w:pPr><w:bidi/></w:pPr>${run(`${hebrew[0]} abc.`)}</w:p>`);
		expect(drawnWords(model)).toEqual([
			{ text: '.', direction: 'rtl' },
			{ text: 'abc', direction: 'ltr' },
			{ text: hebrew[0], direction: 'rtl' },
		]);
	});

	it('orders the text between tabs on its own', async () => {
		const model = await open(
			`<w:p>${run(`${hebrew[0]} ${hebrew[1]}`)}<w:r><w:tab/></w:r>${run(`${hebrew[1]} ${hebrew[0]}`)}</w:p>`,
		);
		expect(drawnWords(model).map((word) => word.text)).toEqual([
			hebrew[1],
			hebrew[0],
			hebrew[0],
			hebrew[1],
		]);
	});

	it('keeps an Arabic word with a tatweel whole', async () => {
		const word = '\u0633\u0640\u0644\u0627\u0645\u061f';
		const model = await open(`<w:p>${run(`one ${word} two`)}</w:p>`);
		expect(drawnWords(model)).toEqual([
			{ text: 'one', direction: 'ltr' },
			{ text: word, direction: 'rtl' },
			{ text: 'two', direction: 'ltr' },
		]);
	});

	it('gives a direction only to the lines that hold right-to-left text', async () => {
		const model = await open(
			`<w:p>${run('plain line')}<w:r><w:br/></w:r>${run(`with ${hebrew[0]}`)}</w:p>`,
		);
		const block = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
		if (block.kind !== 'paragraph') throw new Error('paragraph expected');
		const directed = block.lines.map((line) =>
			line.fragments.some((fragment) => fragment.bidiDirection !== undefined),
		);
		expect(directed).toEqual([false, true]);
	});

	it('leaves plain left-to-right text without a direction', async () => {
		const model = await open(`<w:p>${run('plain (text), 12.')}</w:p>`);
		expect(firstLine(model).fragments.every((part) => part.bidiDirection === undefined)).toBe(true);
	});

	it('mirrors a bracket that stands alone in the PDF export', async () => {
		const model = await open(`<w:p><w:pPr><w:bidi/></w:pPr>${run(`${hebrew[0]} (abc)`)}</w:p>`);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const page = await (await openPdf(bytes)).page(0);
		const drawn = page.spans.map((span) => span.text).join('');
		expect(drawn.indexOf('(')).toBeLessThan(drawn.indexOf('abc'));
		expect(drawn.indexOf(')')).toBeGreaterThan(drawn.indexOf('abc'));
	});

	it('ends a justified right-to-left paragraph at the right margin in the PDF export', async () => {
		const model = await open(
			`<w:p><w:pPr><w:bidi/><w:jc w:val="both"/></w:pPr>${run(`${hebrew[0]} ${hebrew[1]}`)}</w:p>`,
		);
		const { bytes } = await exportDocxPdf(model, { measurer });
		const page = await (await openPdf(bytes)).page(0);
		const starts = page.spans.filter((span) => span.text.trim()).map((span) => span.x);
		// The text area runs from 72 to 540 points: the two short words stand in its right half.
		expect(Math.min(...starts)).toBeGreaterThan(400);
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
