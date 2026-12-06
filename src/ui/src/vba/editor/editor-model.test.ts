import { describe, expect, it } from 'vitest';
import { demoProject } from '../__fixtures__/vba-fixtures';
import { procedureLabel, procedureObjects, proceduresOf } from './code-bar';
import { CodeBuffer, inputEdit } from './code-buffer';
import { closedFind, replaceAllEdit } from './code-find';
import { applyEdit } from './code-history';
import { visibleColumns } from './code-lines';
import {
	LONG_LINE,
	MAX_LINE_MARKS,
	MAX_LINE_TOKENS,
	WindowHighlighter,
	lineSegments,
} from './code-segments';
import { lineStarts, splitLines } from './code-text';
import { clampSize, splitterKey, type SplitterInput } from './editor-splitters';
import { placeRows, treeRows, treeWindow, VIRTUAL_ROWS } from './tree-rows';

const keyOf = (key: string, shiftKey = false) => new KeyboardEvent('keydown', { key, shiftKey });

/** A small deterministic random sequence for the edit fuzz. */
function random(seed: number) {
	let state = seed;
	return () => {
		state = (state * 1103515245 + 12345) % 2147483648;
		return state / 2147483648;
	};
}

describe('code buffer', () => {
	it('keeps lines and starts right through random edits, one changed range at a time', () => {
		const buffer = new CodeBuffer();
		buffer.load('Sub A()\r\n    x = 1\r\nEnd Sub');
		expect(buffer.lines).toEqual(['Sub A()', '    x = 1', 'End Sub']);
		const next = random(7);
		const pieces = ['', 'a', '\n', 'xy\nz', '\n\n', 'End Sub'];
		for (let round = 0; round < 400; round++) {
			const at = Math.floor(next() * (buffer.text.length + 1));
			const length = Math.floor(next() * Math.min(8, buffer.text.length - at + 1));
			const inserted = pieces[Math.floor(next() * pieces.length)]!;
			const removed = buffer.text.slice(at, at + length);
			const expected = buffer.text.slice(0, at) + inserted + buffer.text.slice(at + removed.length);
			buffer.apply({ at, removed, inserted });
			expect(buffer.text).toBe(expected);
			expect(buffer.lines).toEqual(splitLines(expected));
			expect(buffer.starts).toEqual(lineStarts(expected));
		}
	});

	it('gives back the source with its own line ends, built once per change', () => {
		const buffer = new CodeBuffer();
		expect(buffer.load('a\r\nb')).toBe(true);
		expect(buffer.load('a\r\nb')).toBe(false);
		buffer.apply({ at: 1, removed: '', inserted: '\nc' });
		const value = buffer.value;
		expect(value).toBe('a\r\nc\r\nb');
		expect(buffer.value).toBe(value);
		// The host writing back what the pane reported is no change.
		expect(buffer.load(value)).toBe(false);
	});

	it('finds what an input changed from the selection, and falls back when the guess fails', () => {
		const text = 'Dim x\nDim y\nDim z';
		const typed = 'Dim x\nDim yy\nDim z';
		expect(inputEdit(text, typed, [11, 11], [12, 12])).toEqual({
			at: 11,
			removed: '',
			inserted: 'y',
			before: [11, 11],
			after: [12, 12],
		});
		// A paste over a selection.
		const pasted = 'Dim x\nDim Q\nDim z';
		const edit = inputEdit(text, pasted, [10, 11], [11, 11])!;
		expect(applyEdit(text, edit)).toBe(pasted);
		// A selection that does not explain the change: the whole texts are compared.
		const wrong = inputEdit(text, 'Xim x\nDim y\nDim z', [15, 15], [15, 15])!;
		expect(wrong).toMatchObject({ at: 0, removed: 'D', inserted: 'X' });
		expect(inputEdit(text, text, [0, 0], [0, 0])).toBeNull();
	});
});

describe('line segments', () => {
	it('sweeps many tokens and marks on one line in linear time', () => {
		const text = 'ab '.repeat(32_000);
		const tokens = Array.from({ length: 32_000 }, (_, index) => ({
			kind: 'keyword' as const,
			start: index * 3,
			end: index * 3 + 2,
		}));
		const marks = Array.from({ length: 10_000 }, (_, index) => ({
			start: index * 3,
			end: index * 3 + 1,
			className: 'find-match',
		}));
		const began = performance.now();
		const segments = lineSegments(text, tokens, marks);
		expect(performance.now() - began).toBeLessThan(500);
		expect(segments.map((segment) => segment.text).join('')).toBe(text);
		const styled = segments.filter((segment) => segment.className.includes('t-keyword'));
		expect(styled.length).toBeLessThanOrEqual(2 * MAX_LINE_TOKENS);
		expect(segments.filter((segment) => segment.className.includes('find-match')).length).toBe(
			MAX_LINE_MARKS,
		);
	});

	it('keeps the earlier of two overlapping tokens and nests marks', () => {
		expect(
			lineSegments(
				'abcdef',
				[
					{ kind: 'keyword', start: 0, end: 4 },
					{ kind: 'string', start: 2, end: 6 },
				],
				[
					{ start: 1, end: 5, className: 'sq-error' },
					{ start: 2, end: 3, className: 'find-match' },
				],
			),
		).toEqual([
			{ text: 'a', className: 't-keyword' },
			{ text: 'b', className: 't-keyword sq-error' },
			{ text: 'c', className: 't-keyword sq-error find-match' },
			{ text: 'd', className: 't-keyword sq-error' },
			{ text: 'e', className: 't-string sq-error' },
			{ text: 'f', className: 't-string' },
		]);
	});

	it('draws only the asked columns of a line', () => {
		expect(lineSegments('0123456789', [{ kind: 'number', start: 2, end: 8 }], [], 4, 6)).toEqual([
			{ text: '45', className: 't-number' },
		]);
		expect(visibleColumns(800, 400, 8)).toEqual({ from: 0, to: 350, width: 8 });
		expect(visibleColumns(80_000, 400, 8)).toEqual({ from: 9800, to: 10_250, width: 8 });
	});

	it('never sends a very long line to the highlighter', () => {
		const seen: string[] = [];
		const cache = new WindowHighlighter();
		const long = 'x'.repeat(LONG_LINE + 1);
		cache.tokens(['Sub A()', long, 'End Sub'], 0, 3, (source) => {
			seen.push(source);
			return [];
		});
		expect(seen).toEqual(['Sub A()\n\nEnd Sub']);
	});
});

describe('find', () => {
	it('replaces every match, past the highlighting cap', () => {
		const text = 'a\n'.repeat(12_000);
		const edit = replaceAllEdit(text, {
			...closedFind,
			open: true,
			query: 'a',
			replacement: 'bb',
		})!;
		expect(edit.count).toBe(12_000);
		expect(applyEdit(text, { ...edit, before: [0, 0], after: [0, 0] })).toBe('bb\n'.repeat(12_000));
		expect(replaceAllEdit(text, { ...closedFind, open: true, query: 'z' })).toBeNull();
	});
});

describe('object and procedure boxes', () => {
	const procedures = [
		{ name: 'Helper', line: 3, kind: 'Sub' },
		{ name: 'Workbook_Open', line: 9, kind: 'Sub', object: 'Workbook' },
		{ name: 'Worksheet_Change', line: 15, object: 'Worksheet' },
		{ name: 'Workbook_BeforeClose', line: 20, object: 'Workbook' },
	];
	it('lists the objects with events and the procedures of one object', () => {
		expect(procedureObjects(procedures)).toEqual(['Workbook', 'Worksheet']);
		expect(proceduresOf(procedures, '').map((entry) => entry.name)).toEqual(['Helper']);
		expect(proceduresOf(procedures, 'Workbook').map(procedureLabel)).toEqual([
			'Open (Sub)',
			'BeforeClose',
		]);
	});
});

describe('splitters', () => {
	const input: SplitterInput = {
		orientation: 'vertical',
		value: 200,
		min: 160,
		max: 640,
		label: 'Resize',
		controls: 'side',
		change: () => undefined,
	};
	it('moves by arrow keys (Shift for more), Home and End, within its bounds', () => {
		expect(splitterKey(input, keyOf('ArrowRight'))).toBe(216);
		expect(splitterKey(input, keyOf('ArrowLeft', true))).toBe(160);
		expect(splitterKey(input, keyOf('Home'))).toBe(160);
		expect(splitterKey(input, keyOf('End'))).toBe(640);
		expect(splitterKey(input, keyOf('ArrowDown'))).toBeNull();
		const bottom = { ...input, orientation: 'horizontal' as const, inverted: true };
		expect(splitterKey(bottom, keyOf('ArrowUp'))).toBe(216);
		expect(clampSize(9999, 64, 640)).toBe(640);
	});
});

describe('project tree rows', () => {
	it('places thousands of modules in linear time and draws only a window of them', () => {
		const project = demoProject();
		const modules = Array.from({ length: 10_000 }, (_, index) => ({
			id: `M${index}`,
			name: `Module${index}`,
			kind: 'standard' as const,
			source: '',
		}));
		const rows = treeRows({ ...project, modules }, new Set());
		const began = performance.now();
		const placed = placeRows(rows);
		expect(performance.now() - began).toBeLessThan(200);
		expect(placed.at(-1)).toMatchObject({ level: 3, size: 10_000, position: 10_000 });
		expect(treeWindow(0, 600, 24, rows.length)).toEqual({ from: 0, to: 55 });
		expect(treeWindow(0, 600, 24, VIRTUAL_ROWS)).toEqual({ from: 0, to: VIRTUAL_ROWS });
		expect(treeRows({ ...project, modules }, new Set(['group-standard']))).toHaveLength(2);
	});
});
