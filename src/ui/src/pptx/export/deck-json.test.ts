import type { PptxData } from 'ooxml-core/pptx';
import { PptxJsonConverter } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { pendingSlide } from '../render/controller/progressive-deck-controller';
import { buildDeckJson, deckJsonFileName, exportDeckJson } from './deck-json';

const data = {
	slides: [{ id: 's1', elements: [] }],
	width: 960,
	height: 540,
} as unknown as PptxData;

describe('deckJsonFileName', () => {
	it('derives the json name from the source deck name', () => {
		expect(deckJsonFileName('quarterly.pptx')).toBe('quarterly.json');
		expect(deckJsonFileName('show.PPSX')).toBe('show.json');
		expect(deckJsonFileName('already.json')).toBe('already.json');
	});

	/**
	 * Legacy binary `.ppt` is a format the loader really opens (core/ppt), so a
	 * deck sourced from one must export as `report.json`. The private extension
	 * list this used to carry omitted `.ppt`, producing `report.ppt.json`.
	 */
	it('strips a legacy binary .ppt / .pps / .pot source extension', () => {
		expect(deckJsonFileName('report.ppt')).toBe('report.json');
		expect(deckJsonFileName('SHOW.PPS')).toBe('SHOW.json');
		expect(deckJsonFileName('template.pot')).toBe('template.json');
	});

	it('falls back to presentation.json without a source name', () => {
		expect(deckJsonFileName()).toBe('presentation.json');
		expect(deckJsonFileName('   ')).toBe('presentation.json');
		expect(deckJsonFileName(null)).toBe('presentation.json');
	});
});

describe('buildDeckJson', () => {
	it('produces a valid pptx-viewer-json document', () => {
		const json = buildDeckJson(data);
		const doc = PptxJsonConverter.parse(json);
		expect(doc.format).toBe('pptx-viewer-json');
		expect(doc.version).toBe(1);
		expect(doc.slideCount).toBe(1);
		expect(doc.generator).toBe('pptx-viewer');
	});
});

it('writes no file of a deck of which a slide has not loaded', () => {
	expect(() => exportDeckJson({ ...data, slides: [...data.slides, pendingSlide(1)] })).toThrow(
		/not finished loading/u,
	);
});
