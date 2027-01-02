// @vitest-environment happy-dom
import type { TextSegment } from 'ooxml-core/pptx';
import { afterEach, describe, expect, it } from 'vitest';

import { seedNotesEditor } from './notes-html';
import { insertSegments, notesPlace, placeIn, pointIn, segmentsAt } from './notes-place';

const run = (text: string, more: Partial<TextSegment> = {}): TextSegment => ({
	text,
	style: {},
	...more,
});
const BREAK = run('\n', { isParagraphBreak: true });
const equation = run('[Equation]', { equationXml: { 'm:oMath': { 'm:r': { 'm:t': 'x' } } } });
const textOf = (segments: readonly TextSegment[]) => segments.map(({ text }) => text).join('');

function show(segments: TextSegment[]): HTMLElement {
	const field = document.body.appendChild(document.createElement('div'));
	field.contentEditable = 'true';
	seedNotesEditor(field, segments);
	return field;
}

afterEach(() => void document.body.replaceChildren());

describe('a place in the notes', () => {
	it('is found in the text, and back in the field', () => {
		const segments = [run('If '), equation, run(' b'), BREAK, BREAK, run('end')];
		const field = show(segments);
		const { length } = textOf(segments);
		for (const offset of [0, 2, 3, 13, 14, 15, 16, 17, 18, length]) {
			const range = document.createRange();
			range.setStart(...pointIn(field, segments, offset));
			range.collapse(true);
			expect(notesPlace(field, range, textOf(segments)).start).toBe(offset);
		}
	});

	it('moves with the text before it', () => {
		const place = { start: 3, end: 3, text: 'abc' };
		expect(placeIn(place, 'xx abc').start).toBe(6);
		expect(placeIn(place, 'abc').start).toBe(3);
	});
});

describe('insertSegments', () => {
	it('puts text into the run it is in, and never into an equation', () => {
		const segments = [run('ab', { style: { bold: true } }), equation];
		const inText = insertSegments(segments, { start: 1, end: 1 }, [run('X')]);
		expect(textOf(inText.segments)).toBe('aXb[Equation]');
		expect(inText.end).toBe(2);
		expect(inText.segments.at(2)?.style.bold).toBe(true);
		const beside = insertSegments(segments, { start: 5, end: 5 }, [run('X')]);
		expect(textOf(beside.segments)).toBe('ab[Equation]X');
	});

	it('takes the place of a selection over paragraphs', () => {
		const segments = [run('ab'), BREAK, run('cd'), BREAK, run('ef')];
		const { segments: now, end } = insertSegments(segments, { start: 1, end: 7 }, [equation]);
		expect(textOf(now)).toBe('a[Equation]f');
		expect(end).toBe(11);
	});

	it('leaves the bullet with the start of its paragraph', () => {
		const bulletInfo = { char: '•' };
		const { segments } = insertSegments([run('ab', { bulletInfo })], { start: 0, end: 0 }, [
			equation,
		]);
		expect(segments.map((segment) => segment.bulletInfo)).toEqual([bulletInfo, undefined]);
	});
});

describe('segmentsAt', () => {
	it('is what a selection has', () => {
		const segments = [run('If '), equation, run(' b')];
		expect(textOf(segmentsAt(segments, { start: 2, end: 14 }))).toBe(' [Equation] ');
		expect(segmentsAt(segments, { start: 3, end: 13 })).toEqual([equation]);
	});
});
