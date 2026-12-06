import { describe, expect, it } from 'vitest';
import { demoHighlighter, generateModule } from '../__fixtures__/vba-fixtures';
import { indent, newline, outdent } from './code-edits';
import { CodeHistory, applyEdit, diffText } from './code-history';
import { WindowHighlighter, lineSegments } from './code-segments';
import {
	findAll,
	lineOf,
	lineStarts,
	logicalStart,
	offsetOf,
	positionOf,
	procedureAt,
	splitLines,
} from './code-text';

describe('code text', () => {
	const text = 'Sub A()\n    x = 1\nEnd Sub';
	const starts = lineStarts(text);
	it('maps offsets to lines and back', () => {
		expect(starts).toEqual([0, 8, 18]);
		expect(lineOf(starts, 9)).toBe(1);
		expect(positionOf(starts, 12)).toEqual({ line: 2, column: 5 });
		expect(offsetOf(starts, text, 2, 5)).toBe(12);
		expect(offsetOf(starts, text, 2, 99)).toBe(17);
		expect(offsetOf(starts, text, 99)).toBe(18);
		expect(splitLines('a\r\nb')).toEqual(['a', 'b']);
	});
	it('finds the logical line start, procedures and matches', () => {
		expect(logicalStart(['x = 1 + _', '  2 + _', '  3', 'y'], 2)).toBe(0);
		expect(logicalStart(['x = a_', 'y'], 1)).toBe(1);
		const procs = [
			{ name: 'A', line: 1 },
			{ name: 'B', line: 10 },
		];
		expect(procedureAt(procs, 9)?.name).toBe('A');
		expect(procedureAt(procs, 10)?.name).toBe('B');
		expect(procedureAt([{ name: 'A', line: 3 }], 2)).toBeNull();
		expect(findAll('Dim x, X, xx', 'x', { matchCase: false, wholeWord: true })).toEqual([4, 7]);
		expect(findAll('Dim x, X, xx', 'x', { matchCase: true, wholeWord: false })).toEqual([
			4, 10, 11,
		]);
		expect(findAll('aaaa', 'aa', { matchCase: true, wholeWord: false })).toEqual([0, 2]);
		expect(findAll('abc', '', { matchCase: true, wholeWord: false })).toEqual([]);
	});
});

describe('code history', () => {
	it('diffs, applies and reverses an edit', () => {
		const edit = diffText('Dim x', 'Dim yy', [4, 5], [6, 6])!;
		expect(edit).toMatchObject({ at: 4, removed: 'x', inserted: 'yy' });
		expect(applyEdit('Dim x', edit)).toBe('Dim yy');
		expect(applyEdit('Dim yy', edit, true)).toBe('Dim x');
		expect(diffText('a', 'a', [0, 0], [0, 0])).toBeNull();
	});
	it('merges a typing run, keeps 100 steps and redoes', () => {
		let time = 0;
		const history = new CodeHistory(100, () => time);
		history.push({ at: 0, removed: '', inserted: 'a', before: [0, 0], after: [1, 1] }, true);
		time = 100;
		history.push({ at: 1, removed: '', inserted: 'b', before: [1, 1], after: [2, 2] }, true);
		expect(history.undo()).toMatchObject({ at: 0, inserted: 'ab' });
		expect(history.canRedo).toBe(true);
		expect(history.redo()).toMatchObject({ inserted: 'ab' });
		history.seal();
		history.push({ at: 2, removed: '', inserted: 'c', before: [2, 2], after: [3, 3] }, true);
		expect(history.undo()).toMatchObject({ inserted: 'c' });
		for (let i = 0; i < 150; i++)
			history.push({ at: i, removed: '', inserted: 'z', before: [i, i], after: [i + 1, i + 1] });
		let steps = 0;
		while (history.undo()) steps++;
		expect(steps).toBe(100);
	});
});

describe('code edits', () => {
	const text = 'Sub A()\nx = 1\n    y = 2\nEnd Sub';
	const starts = lineStarts(text);
	it('indents to the next tab stop or shifts selected lines', () => {
		expect(indent(text, starts, 9, 9)).toEqual({
			start: 9,
			end: 9,
			insert: '   ',
			select: [12, 12],
		});
		expect(indent(text, starts, 8, 23)).toEqual({
			start: 8,
			end: 23,
			insert: '    x = 1\n        y = 2',
			select: [8, 31],
		});
		expect(outdent(text, starts, 14, 14)).toEqual({
			start: 14,
			end: 23,
			insert: 'y = 2',
			select: [14, 19],
		});
		expect(newline(text, starts, 23, 23).insert).toBe('\n    ');
	});
});

describe('window highlighting', () => {
	it('highlights only the window, splits tokens per line and reuses its cache', () => {
		const lines = splitLines(generateModule(5000));
		let calls = 0;
		let longest = 0;
		const highlighter = (source: string) => {
			calls++;
			longest = Math.max(longest, source.split('\n').length);
			return demoHighlighter(source);
		};
		const cache = new WindowHighlighter();
		const tokens = cache.tokens(lines, 2000, 2080, highlighter);
		expect(tokens).toHaveLength(80);
		expect(longest).toBeLessThanOrEqual(80);
		expect(calls).toBe(1);
		cache.tokens(lines, 2000, 2080, highlighter);
		expect(calls).toBe(1);
		const edited = [...lines];
		edited[2040] = `${edited[2040]} ' changed`;
		cache.tokens(edited, 2000, 2080, highlighter);
		expect(calls).toBe(2);
		expect(cache.tokens(lines, 0, 3, null)).toEqual([[], [], []]);
		expect(
			cache.tokens(lines, 0, 1, () => {
				throw new Error('boom');
			}),
		).toEqual([[]]);
	});

	it('starts a window at its logical line so continuations keep their context', () => {
		const lines = ["' a comment _", 'still comment', 'x = 1'];
		const seen: string[] = [];
		new WindowHighlighter().tokens(lines, 1, 3, (source) => {
			seen.push(source);
			return [];
		});
		expect(seen[0]?.startsWith("' a comment _")).toBe(true);
	});

	it('splits a line into token, squiggle and match segments', () => {
		const segments = lineSegments(
			'Dim x As Long',
			[
				{ kind: 'keyword', start: 0, end: 3 },
				{ kind: 'type', start: 9, end: 13 },
			],
			[{ start: 4, end: 5, className: 'sq-error' }],
		);
		expect(segments).toEqual([
			{ text: 'Dim', className: 't-keyword' },
			{ text: ' ', className: '' },
			{ text: 'x', className: 'sq-error' },
			{ text: ' As ', className: '' },
			{ text: 'Long', className: 't-type' },
		]);
		expect(lineSegments('', [], [])).toEqual([]);
	});
});
