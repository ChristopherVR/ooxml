import { describe, expect, it } from 'vitest';

import type { TextSegment } from '../../core/types';
import {
	createPlainNotesSegments,
	normalizeSegments,
	paragraphsToSegments,
	parsePt,
	segmentsToParagraphs,
	segmentsToPlainText,
} from './notes-segments';

describe('createPlainNotesSegments', () => {
	it('creates a single segment for simple text', () => {
		expect(createPlainNotesSegments('Hello')).toStrictEqual([{ text: 'Hello', style: {} }]);
	});

	it('inserts paragraph breaks for newlines', () => {
		const segments = createPlainNotesSegments('Line 1\nLine 2');
		expect(segments).toHaveLength(3);
		expect(segments[1].isParagraphBreak).toBeTruthy();
	});

	it('returns a single empty segment for empty string', () => {
		expect(createPlainNotesSegments('')).toStrictEqual([{ text: '', style: {} }]);
	});
});

describe('segmentsToPlainText / normalizeSegments', () => {
	it('round-trips paragraph breaks as newlines', () => {
		const segments: TextSegment[] = [
			{ text: 'Line 1', style: {} },
			{ text: '', style: {}, isParagraphBreak: true },
			{ text: 'Line 2', style: {} },
		];
		expect(segmentsToPlainText(segments)).toBe('Line 1\nLine 2');
	});

	it('trims trailing paragraph breaks and empty segments', () => {
		expect(
			normalizeSegments([
				{ text: 'hello', style: {} },
				{ text: '', style: {}, isParagraphBreak: true },
			]),
		).toStrictEqual([{ text: 'hello', style: {} }]);
	});
});

describe('parsePt', () => {
	it('parses numbers and converts px to pt', () => {
		expect(parsePt('12')).toBe(12);
		expect(parsePt('16px')).toBe(12);
		expect(parsePt('abc')).toBeUndefined();
		expect(parsePt(undefined)).toBeUndefined();
	});
});

describe('paragraph conversions', () => {
	it('detects bullet and numbered paragraphs and indent level', () => {
		expect(
			segmentsToParagraphs([{ text: 'Item', style: {}, bulletInfo: { char: '•' } }])[0].bulletType,
		).toBe('bullet');
		expect(
			segmentsToParagraphs([{ text: 'Indented', style: { paragraphMarginLeft: 48 } }])[0]
				.indentLevel,
		).toBe(2);
	});

	it('writes bullet info and indent back onto the first segment', () => {
		const result = paragraphsToSegments([
			{ segments: [{ text: 'Item', style: {} }], bulletType: 'bullet', indentLevel: 3 },
		]);
		expect(result[0].bulletInfo?.char).toBe('•');
		expect(result[0].style.paragraphMarginLeft).toBe(72);
	});
});
