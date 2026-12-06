/**
 * The code pane's overlay: which lines are drawn (the visible ones and a margin either side) and
 * their templates (line numbers, highlighted segments, squiggles, find marks).
 *
 * @module vba/editor/code-lines
 */
import { html, type TemplateResult } from 'lit';
import type { VbaDiagnosticEntry, VbaHighlighter } from '../types';
import type { CodeFindState } from './code-find';
import { lineSegments, type LineMark, type WindowHighlighter } from './code-segments';
import { lineOf, wordEnd } from './code-text';

/** Pixel height of a code line; the stylesheet uses the same value. */
export const LINE_HEIGHT = 19;
/** Lines drawn above and below the visible ones, so short scrolls need no redraw. */
export const OVERSCAN = 40;
/** Lines assumed visible before the pane has a size (a detached or hidden pane). */
const FALLBACK_ROWS = 40;

export interface CodeWindow {
	from: number;
	to: number;
}

/** The lines to draw for a scroll position and viewport height. */
export function visibleWindow(scrollTop: number, height: number, count: number): CodeWindow {
	const first = Math.floor(Math.max(0, scrollTop) / LINE_HEIGHT);
	const rows = height > 0 ? Math.ceil(height / LINE_HEIGHT) + 1 : FALLBACK_ROWS;
	return {
		from: Math.max(0, first - OVERSCAN),
		to: Math.min(count, first + rows + OVERSCAN),
	};
}

/** Squiggle marks per 0-based line. */
function diagnosticMarks(
	lines: readonly string[],
	diagnostics: readonly VbaDiagnosticEntry[],
	window: CodeWindow,
): Map<number, LineMark[]> {
	const marks = new Map<number, LineMark[]>();
	for (const item of diagnostics) {
		const index = Math.trunc(item.line) - 1;
		if (index < window.from || index >= window.to) continue;
		const text = lines[index] ?? '';
		const start = Math.min(Math.max(0, Math.trunc(item.column) - 1), Math.max(0, text.length - 1));
		const end = item.length ? Math.min(text.length, start + item.length) : wordEnd(text, start);
		const list = marks.get(index) ?? [];
		list.push({ start, end: Math.max(end, start + 1), className: `sq-${item.severity}` });
		marks.set(index, list);
	}
	return marks;
}

/** Find marks per 0-based line for the matches inside the window. */
function findMarks(
	starts: readonly number[],
	find: CodeFindState,
	window: CodeWindow,
	marks: Map<number, LineMark[]>,
): void {
	if (!find.open || !find.query) return;
	const low = starts[window.from] ?? 0;
	const high = starts[window.to] ?? Number.POSITIVE_INFINITY;
	// The matches are sorted: binary search the first one in the window.
	let left = 0;
	let right = find.matches.length;
	while (left < right) {
		const mid = (left + right) >> 1;
		if ((find.matches[mid] ?? 0) < low) left = mid + 1;
		else right = mid;
	}
	for (let index = left; index < find.matches.length; index++) {
		const at = find.matches[index]!;
		if (at >= high) break;
		const line = lineOf(starts, at);
		const start = at - (starts[line] ?? 0);
		const list = marks.get(line) ?? [];
		const current = index === find.current ? ' find-current' : '';
		list.push({ start, end: start + find.query.length, className: `find-match${current}` });
		marks.set(line, list);
	}
}

export interface RenderLinesInput {
	lines: readonly string[];
	starts: readonly number[];
	window: CodeWindow;
	tokens: WindowHighlighter;
	highlighter: VbaHighlighter | null;
	diagnostics: readonly VbaDiagnosticEntry[];
	find: CodeFindState;
}

/** The window's line-number and code templates. */
export function renderLines(input: RenderLinesInput): {
	numbers: TemplateResult[];
	lines: TemplateResult[];
} {
	const { lines, window } = input;
	const tokens = input.tokens.tokens(lines, window.from, window.to, input.highlighter);
	const marks = diagnosticMarks(lines, input.diagnostics, window);
	findMarks(input.starts, input.find, window, marks);
	const numbers: TemplateResult[] = [];
	const drawn: TemplateResult[] = [];
	for (let index = window.from; index < window.to; index++) {
		const top = `top: ${index * LINE_HEIGHT}px`;
		const text = lines[index] ?? '';
		const segments = lineSegments(text, tokens[index - window.from] ?? [], marks.get(index) ?? []);
		numbers.push(html`<div class="number" style=${top}>${index + 1}</div>`);
		drawn.push(
			html`<div class="line" style=${top}
				>${segments.map((segment) =>
					segment.className
						? html`<span class=${segment.className}>${segment.text}</span>`
						: segment.text,
				)}</div
			>`,
		);
	}
	return { numbers, lines: drawn };
}
