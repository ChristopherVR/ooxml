// Paragraph spacing against what desktop Word measured (`__fixtures__/word-spacing/
// spacing-probe.json`, written by `scripts/docx-word-spacing-probe.ps1`): the same small documents
// are rebuilt (`word-spacing-docs.ts`), laid out and compared paragraph by paragraph (page exact,
// top y within 1 pt: Word reports positions in whole 0.75 pt pixels).
//
// Measured rules this pins (identical in compatibility modes 12, 14 and 15):
//  - without `w:doNotUseHTMLParagraphAutoSpacing`, two paragraphs are `max(after, before)` apart,
//    `beforeAutospacing`/`afterAutospacing` are 14 pt, and the first paragraph of a section that
//    starts a page keeps `max(0, before - previous after)`;
//  - with it, the spaces add and the autospacing flags are ignored (the twips are used);
//  - into and out of a table the spaces always add; a page or column top (after a page break,
//    `pageBreakBefore`, an overflow or a column break) drops the space before.
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import { layoutDocumentModel } from './layout/layout';
import type { LayoutPageBox } from './layout/result';
import { wordProbeMeasurer } from './word-measurer';
import { packProbe, para, probeDocx } from './word-spacing-docs';

interface Row {
	label: string;
	page: number;
	y: number;
}
interface Probe {
	configs: { mode: number; noHtmlAutoSpacing: boolean; groups: Record<string, Row[]> }[];
}
const probe = JSON.parse(
	readFileSync(
		new URL('./__fixtures__/word-spacing/spacing-probe.json', import.meta.url),
		'utf8',
	).replace(/^﻿/, ''),
) as Probe;
const measurer = wordProbeMeasurer;
const PT_PER_PX = 0.75;

/** Page and top y (pt) of the first line of each labelled paragraph outside tables. */
function positions(pages: LayoutPageBox[]): Map<string, { page: number; y: number }> {
	const found = new Map<string, { page: number; y: number }>();
	for (const page of pages)
		for (const column of page.columns) {
			// Paragraphs inside a table cell are positioned relative to the cell, so only top-level ones.
			for (const box of column.blocks) {
				if (box.kind !== 'paragraph') continue;
				const text = box.lines.flatMap((line) => line.fragments.map((f) => f.text)).join('');
				const label = /([A-Za-z]\w*)$/.exec(text)?.[1];
				if (!label || found.has(label)) continue;
				found.set(label, {
					page: page.index + 1,
					y: (page.marginTopPx + box.yPx + (box.lines[0]?.yPx ?? 0)) * PT_PER_PX,
				});
			}
		}
	return found;
}

const configs = probe.configs.map((c) => ({
	name: `compat ${c.mode}, doNotUseHTMLParagraphAutoSpacing ${c.noHtmlAutoSpacing ? 'on' : 'off'}`,
	...c,
}));

describe('paragraph spacing against the Word probe', () => {
	it('omits automatic spacing at the start of the document and within one list', async () => {
		const auto = 'w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"';
		const list = (id: number) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`;
		const body = [
			para('Start', auto),
			para('First', auto, list(1)),
			para('Second', auto, list(1)),
			para('Other', auto, list(3)),
		].join('');
		const { model } = await loadDocx(await packProbe(body, undefined, 15, false));
		const ours = positions(layoutDocumentModel(model, measurer).pages);
		expect(ours.get('Start')?.y).toBe(72);
		const gap = (a: string, b: string) => ours.get(b)!.y - ours.get(a)!.y;
		expect(gap('Second', 'Other') - gap('First', 'Second')).toBeCloseTo(14);
	});

	it('drops an automatic space next to an item of the same list, whatever that item sets', async () => {
		const none = 'w:before="0" w:beforeAutospacing="0" w:after="0" w:afterAutospacing="0"';
		const auto = 'w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"';
		const after6 = 'w:before="0" w:beforeAutospacing="0" w:after="120" w:afterAutospacing="0"';
		// Lists 2 and 3 draw their markers in the text's font, so every line has the same height.
		const list = (id: number) => `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${id}"/></w:numPr>`;
		const body = [
			para('Top', none),
			para('One', auto, list(2)),
			para('Two', after6, list(2)),
			para('Three', auto, list(2)),
			para('Four', none),
			para('Five', auto, list(3)),
			para('End', none),
		].join('');
		const { model } = await loadDocx(await packProbe(body, undefined, 15, false));
		const ours = positions(layoutDocumentModel(model, measurer).pages);
		// The labels of list 2's items start with its `o` marker.
		const gap = (a: string, b: string) => ours.get(b)!.y - ours.get(a)!.y;
		// Word 16, modes 14 and 15: the 14 pt automatic space next to a paragraph outside the list
		// (Four to Five), none between One and Two, the 6 pt Two sets before Three.
		const outside = gap('Four', 'Five');
		expect(gap('Top', 'oOne')).toBeCloseTo(outside);
		expect(outside - gap('oOne', 'oTwo')).toBeCloseTo(14);
		expect(outside - gap('oTwo', 'oThree')).toBeCloseTo(8);
		expect(gap('oThree', 'Four')).toBeCloseTo(outside);
	});

	it('drops the automatic space between items of one list in a table cell', async () => {
		const auto = 'w:before="100" w:beforeAutospacing="1" w:after="100" w:afterAutospacing="1"';
		const list = `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="2"/></w:numPr>`;
		const cell = [para('Lead', auto), para('One', auto, list), para('Two', auto, list)].join('');
		const body = `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${cell}</w:tc></w:tr></w:tbl><w:p/>`;
		const { model } = await loadDocx(await packProbe(body, undefined, 15, false));
		const table = layoutDocumentModel(model, measurer).pages[0]!.columns[0]!.blocks[0]!;
		if (table.kind !== 'table') throw new Error('expected the table first');
		const [lead, one, two] = table.rows[0]!.cells[0]!;
		// Word 16: 14 pt between the lead paragraph and the list, none between the two items.
		const leadToOne = (one!.yPx - lead!.yPx) * PT_PER_PX;
		const oneToTwo = (two!.yPx - one!.yPx) * PT_PER_PX;
		expect(leadToOne - oneToTwo).toBeCloseTo(14);
	});

	it('measured the three compatibility modes with and without the option', () => {
		expect(configs.map((c) => `${c.mode}/${c.noHtmlAutoSpacing}`)).toEqual([
			'15/false',
			'15/true',
			'14/false',
			'14/true',
			'12/false',
			'12/true',
		]);
	});
	describe.each(configs)('$name', (config) => {
		it.each(Object.keys(config.groups))('%s', async (group) => {
			const loaded = await loadDocx(await probeDocx(group, config.mode, config.noHtmlAutoSpacing));
			const ours = positions(layoutDocumentModel(loaded.model, measurer).pages);
			const wrong: string[] = [];
			for (const row of config.groups[group]!) {
				const mine = ours.get(row.label);
				if (!mine) continue; // table cell paragraphs and section-break leftovers
				if (mine.page !== row.page || Math.abs(mine.y - row.y) > 1)
					wrong.push(
						`${row.label}: page ${mine.page} y ${mine.y.toFixed(1)}, Word ${row.page}/${row.y}`,
					);
			}
			expect(wrong).toEqual([]);
		});
	});
});
