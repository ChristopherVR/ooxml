import JSZip from 'jszip';
import { describe, expect, it } from 'vitest';
import type { Paragraph } from '../model';
import { loadDocx } from '../parse';
import { acceptAllRevisions, listRevisions, rejectAllRevisions } from '../revision-commands';
import { bodyText, COMPARE_OPTIONS, docx, p } from '../test-support/compare-docs';
import { compareDocuments } from './compare';

async function resolved(bytes: Uint8Array, mode: 'accept' | 'reject') {
	const loaded = await loadDocx(bytes);
	const resolve = mode === 'accept' ? acceptAllRevisions : rejectAllRevisions;
	const model = (await loadDocx(await loaded.save(resolve(loaded.model)))).model;
	expect(listRevisions(model)).toEqual([]);
	return model;
}

async function expectRoundTrip(original: string[], revised: string[]) {
	const result = await compareDocuments(await docx(p(...original)), await docx(p(...revised)), {
		...COMPARE_OPTIONS,
	});
	expect(bodyText(await resolved(result.bytes, 'accept'))).toEqual(revised);
	expect(bodyText(await resolved(result.bytes, 'reject'))).toEqual(original);
	return result;
}

const moves = (result: Awaited<ReturnType<typeof compareDocuments>>) =>
	listRevisions(result.model).filter(
		(entry) => entry.kind === 'moveFrom' || entry.kind === 'moveTo',
	);

describe('compareDocuments moves', () => {
	it('records a sentence moved within its paragraph as Word does', async () => {
		const result = await expectRoundTrip(
			[
				'First sentence stays here. The quick brown fox jumps over everything. Last sentence ends it.',
				'Second paragraph unchanged entirely.',
			],
			[
				'The quick brown fox jumps over everything. First sentence stays here. Last sentence ends it.',
				'Second paragraph unchanged entirely.',
			],
		);
		const found = moves(result);
		expect(found.map((entry) => entry.kind).sort()).toEqual(['moveFrom', 'moveTo']);
		expect(new Set(found.map((entry) => entry.move?.name)).size).toBe(1);
		const paragraph = result.model.blocks[0] as Paragraph;
		expect(paragraph.runs.filter((run) => run.revision?.move).map((run) => run.text)).toEqual([
			'First sentence stays here.',
			'First sentence stays here.',
		]);
		const xml = await (
			await JSZip.loadAsync(result.bytes)
		)
			.file('word/document.xml')!
			.async('string');
		expect(xml.match(/<w:moveFromRangeStart\b/g)).toHaveLength(1);
		expect(xml.match(/<w:moveToRangeStart\b/g)).toHaveLength(1);
		expect(result.notCompared).not.toContain('moves');
	});

	it('records text moved to another paragraph', async () => {
		const sentence =
			'The quick brown fox jumps over the lazy dog while the farmer watches from the porch.';
		const result = await expectRoundTrip(
			[
				`Opening words of the first paragraph go here. ${sentence} Then more words follow.`,
				'Middle paragraph remains the same.',
				'Closing paragraph text is here and continues on.',
			],
			[
				'Opening words of the first paragraph go here. Then more words follow.',
				'Middle paragraph remains the same.',
				`Closing paragraph text is here ${sentence} and continues on.`,
			],
		);
		expect(
			moves(result)
				.map((entry) => entry.kind)
				.sort(),
		).toEqual(['moveFrom', 'moveTo']);
		expect(result.notCompared).not.toContain('moves');
	});

	it('records a moved paragraph whose text also appears elsewhere', async () => {
		const result = await expectRoundTrip(
			[
				'Repeated clause text here.',
				'Alpha one paragraph.',
				'Beta two paragraph.',
				'Gamma three paragraph.',
				'Repeated clause text here.',
			],
			[
				'Alpha one paragraph.',
				'Beta two paragraph.',
				'Repeated clause text here.',
				'Gamma three paragraph.',
				'Repeated clause text here.',
			],
		);
		expect(moves(result).length).toBeGreaterThanOrEqual(2);
		expect(result.notCompared).not.toContain('moves');
	});

	it('records a move with the formatting changes of its moved-to text and paragraph', async () => {
		const original = p(
			'Moved paragraph with some words.',
			'Alpha one paragraph.',
			'Beta two paragraph.',
			'Gamma three paragraph.',
			'Delta four paragraph.',
		);
		const revised =
			p('Alpha one paragraph.', 'Beta two paragraph.', 'Gamma three paragraph.') +
			'<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t xml:space="preserve">Moved paragraph </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">with </w:t></w:r><w:r><w:t>some words.</w:t></w:r></w:p>' +
			p('Delta four paragraph.');
		const result = await compareDocuments(
			await docx(original),
			await docx(revised),
			COMPARE_OPTIONS,
		);
		const kinds = listRevisions(result.model).map((entry) => entry.kind);
		expect(kinds).toEqual(
			expect.arrayContaining(['moveFrom', 'moveTo', 'formatChange', 'paragraphChange']),
		);
		expect(result.notCompared).not.toContain('moves');
		const moved = (
			blocks: ReturnType<typeof bodyText>,
			model: Awaited<ReturnType<typeof resolved>>,
		) => model.blocks[blocks.indexOf('Moved paragraph with some words.')] as Paragraph;
		const accepted = await resolved(result.bytes, 'accept');
		const acceptedParagraph = moved(bodyText(accepted), accepted);
		expect(bodyText(accepted).indexOf('Moved paragraph with some words.')).toBe(3);
		expect(acceptedParagraph.align).toBe('center');
		expect(acceptedParagraph.runs.find((run) => run.text.startsWith('with'))?.bold).toBe(true);
		const rejected = await resolved(result.bytes, 'reject');
		const rejectedParagraph = moved(bodyText(rejected), rejected);
		expect(bodyText(rejected).indexOf('Moved paragraph with some words.')).toBe(0);
		expect(rejectedParagraph.align ?? 'left').not.toBe('center');
		expect(rejectedParagraph.runs.some((run) => run.bold)).toBe(false);
	});

	it('leaves short moved words as a deletion and an insertion', async () => {
		const result = await expectRoundTrip(
			['Red green blue yellow orange purple.'],
			['Red blue yellow orange green purple.'],
		);
		expect(moves(result)).toEqual([]);
		expect(result.notCompared).not.toContain('moves');
	});
});
