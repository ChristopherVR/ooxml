import { describe, expect, it } from 'vitest';

import type { TextSegment } from '../../core/types';
import {
	createPlainNotesSegments,
	editPlainNotes,
	plainEditEnd,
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

describe('editPlainNotes with an equation', () => {
	const equation = (name: string): TextSegment => ({
		text: '[Equation]',
		style: {},
		equationXml: { 'm:oMath': { name } },
	});
	const run = (text: string): TextSegment => ({ text, style: {} });
	/** The notes, with an equation as its name in angle brackets. */
	const shown = (segments: TextSegment[]) =>
		segments
			.map(({ text, equationXml }) =>
				equationXml ? `<${(equationXml['m:oMath'] as { name: string }).name}>` : text,
			)
			.join('');
	const [one, two] = [equation('1'), equation('2')];

	it.each<[string, TextSegment[], string, number | undefined, string]>([
		['its like typed before it', [one], '[[Equation]', 1, '[<1>'],
		['its like typed after it', [one], '[Equation]]', 11, '<1>]'],
		['typing around it', [run('a '), one, run(' b')], 'an [Equation] big', 2, 'an <1> big'],
		['the same words typed before it', [one], '[Equation][Equation]', 10, '[Equation]<1>'],
		['the same words typed after it', [one], '[Equation][Equation]', 20, '<1>[Equation]'],
		['typing into it', [run('x'), one], 'x[Equaztion]', 7, 'x<1>z'],
		['the first of two deleted', [one, two], '[Equation]', 0, '<2>'],
		['the second of two deleted', [one, two], '[Equation]', 10, '<1>'],
		['a character of it deleted', [run('If '), one], 'If [Equation', 12, 'If '],
		['it deleted with its text', [run('a'), one, run('b')], '', undefined, ''],
		['text changed on both sides', [run('a'), one, run('b')], 'c[Equation]d', undefined, 'c<1>d'],
	])('knows %s', (_name, segments, text, caret, expected) => {
		expect(shown(editPlainNotes(segments, text, caret))).toBe(expected);
	});

	it.each<[string, TextSegment[], string, number | undefined, number]>([
		['in text, where the field has it', [run('ab')], 'aXb', 2, 2],
		['after an equation that was typed into', [run('If '), one], 'If [Eqaauation]', 8, 15],
		['before one', [one], '[[Equation]', 1, 1],
	])('tells where an edit %s ended', (_name, segments, text, caret, expected) => {
		expect(plainEditEnd(segments, text, caret)).toBe(expected);
	});
});
