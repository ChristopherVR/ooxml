// Line heights of lines holding content controls against what desktop Word measured
// (`__fixtures__/word-content-control/line-probe.json`, written by
// `scripts/docx-word-content-control-probe.ps1`).
//
// What the probe showed (the corpus gap `content-control-line-height`): a content control does not
// change its line. A check box content control and a plain MS Gothic run give the same 14.5 pt line
// at 11 pt (against 12.5 pt for Courier New), so the line height follows the FONT of the symbol,
// which the host's measurer owns. `word-measurer.ts` carries the measured heights; the layout only
// has to ask for the font of each run. The symbol of a Courier New run, in or out of a check box,
// is drawn in Segoe UI Symbol and the line takes its ascent (15 pt), which the layout gives through
// `layout/word-symbol-fallback.ts` (the per-font probe in `__fixtures__/word-symbol-fallback/`).
//
// The probe was re-recorded with Word 16.0.20625 on Windows build 26300. Its first recording
// (Word 16.0.20527) had the plain Courier New symbol at 12 pt and the check box at 15.75 pt, which
// no font rule could give; Word now lays both out on Segoe UI Symbol. Positions are read on the
// screen's pixel grid (0.5 pt at 144 dpi, 0.75 pt at 96 dpi), hence the 1 pt tolerance.
import { readFileSync } from 'node:fs';
import { describe, expect, it } from 'vitest';
import { loadDocx } from './index';
import { layoutDocumentModel } from './layout/layout';
import { wordProbeMeasurer } from './word-measurer';
import { contentControlCases, contentControlDocx } from './word-content-control-docs';

interface Probe {
	cases: string[];
	rows: { label: string; y: number }[];
}
const probe = JSON.parse(
	readFileSync(
		new URL('./__fixtures__/word-content-control/line-probe.json', import.meta.url),
		'utf8',
	).replace(/^﻿/, ''),
) as Probe;
const PT_PER_PX = 0.75;

/** Top y (pt) of every paragraph, in order. */
async function tops(): Promise<number[]> {
	const loaded = await loadDocx(await contentControlDocx());
	const out: number[] = [];
	for (const page of layoutDocumentModel(loaded.model, wordProbeMeasurer).pages)
		for (const column of page.columns)
			for (const box of column.blocks)
				if (box.kind === 'paragraph')
					out.push((page.marginTopPx + box.yPx + (box.lines[0]?.yPx ?? 0)) * PT_PER_PX);
	return out;
}

describe('content control line heights against the Word probe', () => {
	it('measured every case the generator builds', () => {
		expect(probe.cases).toEqual(Object.keys(contentControlCases));
	});
	it.each(Object.keys(contentControlCases))('%s', async (name) => {
		const at = probe.cases.indexOf(name);
		const ours = await tops();
		const wordHeight = probe.rows[2 * at + 2]!.y - probe.rows[2 * at + 1]!.y;
		const ourHeight = ours[2 * at + 2]! - ours[2 * at + 1]!;
		expect(Math.abs(ourHeight - wordHeight)).toBeLessThanOrEqual(1);
	});
});
