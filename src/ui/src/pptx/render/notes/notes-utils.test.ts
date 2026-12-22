import type { PptxSlide, TextSegment } from 'ooxml-core/pptx';
import { describe, expect, it } from 'vitest';

import { resolveNotesSegments, normalizeNotesLinkUrl } from './notes-editor';
import { buildNotesPrintHtml } from './notes-print';

function makeSlide(overrides: Partial<PptxSlide> = {}): PptxSlide {
	return { id: 's1', rId: 'rId2', slideNumber: 1, elements: [], ...overrides };
}

describe('resolveNotesSegments', () => {
	it('prefers rich notesSegments when present', () => {
		const segs: TextSegment[] = [{ text: 'Rich', style: { bold: true } }];
		expect(resolveNotesSegments(makeSlide({ notesSegments: segs }))).toStrictEqual(segs);
	});

	it('falls back to plain notes when no segments', () => {
		expect(resolveNotesSegments(makeSlide({ notes: 'Plain' }))).toStrictEqual([
			{ text: 'Plain', style: {} },
		]);
	});

	it('returns a single empty segment for an undefined slide', () => {
		expect(resolveNotesSegments(undefined)).toStrictEqual([{ text: '', style: {} }]);
	});

	it("fills a segment's missing fontSize from the deck's notesStyle level 0", () => {
		const slide = makeSlide({ notes: 'Plain' });
		const result = resolveNotesSegments(slide, { 0: { fontSize: 24 } });
		expect(result[0].style.fontSize).toBe(24);
	});

	it('never overrides a segment that already carries an explicit style', () => {
		const segs: TextSegment[] = [{ text: 'Rich', style: { fontSize: 30 } }];
		const result = resolveNotesSegments(makeSlide({ notesSegments: segs }), {
			0: { fontSize: 24 },
		});
		expect(result[0].style.fontSize).toBe(30);
	});
});

describe('normalizeNotesLinkUrl', () => {
	it('leaves http(s) URLs intact and prefixes bare hosts', () => {
		expect(normalizeNotesLinkUrl('https://a.com')).toBe('https://a.com');
		expect(normalizeNotesLinkUrl('  example.com ')).toBe('https://example.com');
	});
});

describe('buildNotesPrintHtml', () => {
	it('builds a page per slide with the localised label and escaped notes', () => {
		const html = buildNotesPrintHtml(
			[
				makeSlide({ id: 'a', slideNumber: 1, notes: 'first & <b>note</b>' }),
				makeSlide({ id: 'b', slideNumber: 2, notes: 'second' }),
			],
			(n) => `Slide ${n}`,
		);
		expect(html.match(/slide-page/gu)?.length).toBeGreaterThanOrEqual(2);
		expect(html).toContain('Slide 1');
		expect(html).toContain('Slide 2');
		expect(html).toContain('first &amp; &lt;b&gt;note&lt;/b&gt;');
		expect(html).not.toContain('<b>note</b>');
	});

	it('renders bullet and numbered prefixes', () => {
		const html = buildNotesPrintHtml(
			[
				makeSlide({
					notesSegments: [
						{ text: 'Bulleted', style: {}, bulletInfo: { char: '•' } },
						{ text: '', style: {}, isParagraphBreak: true },
						{ text: 'Numbered', style: {}, bulletInfo: { autoNumType: 'arabicPeriod' } },
					],
				}),
			],
			(n) => `Slide ${n}`,
		);
		expect(html).toContain('• Bulleted');
		expect(html).toContain('1. Numbered');
	});

	it('falls back to the previous hardcoded 9pt notes-text size when no notesStyle is given', () => {
		const html = buildNotesPrintHtml([makeSlide({ notes: 'x' })], (n) => `Slide ${n}`);
		expect(html).toContain('.notes-text { font-size:9pt; }');
	});

	it("uses the deck's authored notesStyle level-0 font size/family instead of the hardcoded default", () => {
		const html = buildNotesPrintHtml([makeSlide({ notes: 'x' })], (n) => `Slide ${n}`, {
			0: { fontSize: 32, fontFamily: 'Calibri' }, // 32px -> 24pt
		});
		expect(html).toContain('font-size:24pt');
		expect(html).toContain('font-family:Calibri, Arial, sans-serif');
		expect(html).not.toContain('font-size:9pt');
	});
});

describe('buildNotesPrintHtml with hostile notesStyle values', () => {
	const style = (fontFamily: string, color: string) =>
		buildNotesPrintHtml([makeSlide({ notes: 'x' })], (n) => `Slide ${n}`, {
			0: { fontSize: 12, fontFamily, color },
		});

	it('keeps a font name that closes the rule inside a quoted string', () => {
		const html = style('Evil;}body{background:url(https://tracker.test/p.gif)}/*', '#112233');
		const css = /<style>([\s\S]*?)<\/style>/u.exec(html)?.[1] ?? '';
		// The whole name is one quoted string, so no rule or url() is parsed out of it.
		expect(css).toContain('font-family:"Evil;}body{background:url(https://tracker.test/p.gif)}/*"');
		expect(css.replace(/"[^"]*"/gu, '""')).not.toMatch(/url\(|body\{background/u);
	});

	it('drops line breaks and a closing style tag from a font name', () => {
		const html = style('A\n</style><img src=x>', '#112233');
		expect(html.match(/<\/style>/gu)).toHaveLength(1);
		expect(html).not.toContain('<img');
	});

	it('drops a colour that is not a plain CSS colour', () => {
		const html = style('Calibri', 'red;}body{background:url(https://tracker.test/p.gif)}');
		expect(html).not.toContain('tracker.test');
		expect(html).toContain('font-family:Calibri, Arial, sans-serif');
		expect(
			buildNotesPrintHtml([makeSlide({ notes: 'x' })], (n) => `S${n}`, { 0: { color: '#0a1B2c' } }),
		).toContain('color:#0a1B2c');
	});
});
