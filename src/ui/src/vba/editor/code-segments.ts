/**
 * What the code pane draws for each visible line: the host's tokens for a window of lines
 * (highlighted on demand and cached per line, so a keystroke re-highlights a few dozen lines, not
 * the module) split with the squiggles and find marks into styled segments. DOM-free.
 *
 * @module vba/editor/code-segments
 */
import type { VbaHighlighter, VbaTokenKind } from '../types';
import { continues, logicalStart } from './code-text';

/** A token within one line: `start` and `end` are line offsets. */
export interface LineToken {
	kind: VbaTokenKind;
	start: number;
	end: number;
}

/** A styled range within one line (a squiggle, a find match). */
export interface LineMark {
	start: number;
	end: number;
	className: string;
}

/** A run of a line's text with the classes that style it. */
export interface Segment {
	text: string;
	className: string;
}

interface Cached {
	text: string;
	continued: boolean;
	tokens: LineToken[];
}

/** How many cached lines to keep before entries outside the window are dropped. */
const CACHE_LIMIT = 4000;

export class WindowHighlighter {
	private cache = new Map<number, Cached>();
	/** Milliseconds the last highlighter call took (0 when the window came from the cache). */
	lastMs = 0;
	/** How many lines the last highlighter call covered. */
	lastLines = 0;

	/** Forget every cached line (a new highlighter or a new module). */
	reset(): void {
		this.cache.clear();
	}

	/** Tokens of lines `from` to `to` (exclusive), highlighting the window when any line changed. */
	tokens(
		lines: readonly string[],
		from: number,
		to: number,
		highlight: VbaHighlighter | null,
	): LineToken[][] {
		this.lastMs = 0;
		if (!highlight) return lines.slice(from, to).map(() => []);
		const fresh = (index: number) => {
			const entry = this.cache.get(index);
			return (
				!!entry &&
				entry.text === lines[index] &&
				entry.continued === continues(lines[index - 1] ?? '')
			);
		};
		let stale = false;
		for (let index = from; index < to && !stale; index++) stale = !fresh(index);
		if (stale) this.fill(lines, from, to, highlight);
		return lines.slice(from, to).map((_, offset) => this.cache.get(from + offset)?.tokens ?? []);
	}

	private fill(lines: readonly string[], from: number, to: number, highlight: VbaHighlighter) {
		if (this.cache.size > CACHE_LIMIT) this.cache.clear();
		const start = logicalStart(lines, from);
		const window = lines.slice(start, to);
		const offsets: number[] = [];
		let total = 0;
		for (const line of window) {
			offsets.push(total);
			total += line.length + 1;
		}
		const began = performance.now();
		let found: readonly { kind: VbaTokenKind; start: number; end: number }[] = [];
		try {
			found = highlight(window.join('\n'));
		} catch {
			found = [];
		}
		this.lastMs = performance.now() - began;
		this.lastLines = window.length;
		const perLine: LineToken[][] = window.map(() => []);
		let line = 0;
		const sorted = Array.isArray(found) ? [...found].sort((a, b) => a.start - b.start) : [];
		for (const token of sorted) {
			if (!(token.end > token.start)) continue;
			while (line + 1 < offsets.length && (offsets[line + 1] ?? 0) <= token.start) line++;
			// A token may run over line ends (a continued comment); split it per line.
			for (let at = line; at < window.length; at++) {
				const base = offsets[at] ?? 0;
				const length = window[at]?.length ?? 0;
				if (token.start >= base + length + 1) continue;
				if (token.end <= base) break;
				const start = Math.max(0, token.start - base);
				const end = Math.min(length, token.end - base);
				if (end > start) perLine[at]?.push({ kind: token.kind, start, end });
			}
		}
		window.forEach((text, offset) => {
			const index = start + offset;
			this.cache.set(index, {
				text,
				continued: continues(lines[index - 1] ?? ''),
				tokens: perLine[offset] ?? [],
			});
		});
	}
}

/** Split `text` at every token and mark edge; each segment names its token kind and marks. */
export function lineSegments(
	text: string,
	tokens: readonly LineToken[],
	marks: readonly LineMark[],
): Segment[] {
	if (!text) return [];
	const edges = new Set<number>([0, text.length]);
	for (const range of [...tokens, ...marks]) {
		edges.add(Math.min(Math.max(range.start, 0), text.length));
		edges.add(Math.min(Math.max(range.end, 0), text.length));
	}
	const points = [...edges].sort((a, b) => a - b);
	const segments: Segment[] = [];
	for (let index = 0; index + 1 < points.length; index++) {
		const start = points[index]!;
		const end = points[index + 1]!;
		if (end <= start) continue;
		const token = tokens.find((item) => item.start <= start && item.end >= end);
		const classes = token ? [`t-${token.kind}`] : [];
		for (const mark of marks)
			if (mark.start <= start && mark.end >= end) classes.push(mark.className);
		const className = classes.join(' ');
		const previous = segments.at(-1);
		if (previous && previous.className === className) previous.text += text.slice(start, end);
		else segments.push({ text: text.slice(start, end), className });
	}
	return segments;
}
