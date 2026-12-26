import { fail } from './package-common';
import { decodeVisioPlainText } from './plain-text';
import type { VisioTextRange, VisioTextRangesEdit } from './edit-text-range-commands';

interface Token {
	node: Node;
	start: number;
	end: number;
	field?: boolean;
	/** `cp`, `pp` or `tp`: the row that formats the text or the paragraphs after it. */
	marker?: string;
}
interface Item {
	position: number;
	priority: number;
	node: Node;
}

function tokensOf(node: Element): { tokens: Token[]; stored: string } {
	const tokens: Token[] = [];
	let stored = '';
	for (const part of Array.from(node.childNodes)) {
		const start = stored.length;
		// A field is one atomic token: its cached text counts, but ranges may not enter it.
		const name = part.nodeType === 1 ? (part as Element).localName : undefined;
		if (part.nodeType === 3 || part.nodeType === 4) stored += part.nodeValue ?? '';
		else if (name === 'fld') stored += part.textContent ?? '';
		tokens.push({
			node: part,
			start,
			end: stored.length,
			...(name === 'fld' ? { field: true } : name ? { marker: name } : {}),
		});
	}
	return { tokens, stored };
}

/**
 * Text typed at the start of a paragraph, or in an empty one, is sent with a character beside it. Once
 * line breaks are involved that character has to keep its own format and paragraph, so a replacement
 * that only adds to what it replaces becomes an insertion.
 */
function insertion(text: string, range: VisioTextRange): VisioTextRange {
	const replaced = text.slice(range.start, range.end);
	if (!range.text.includes('\n') || !range.text) return range;
	if (range.text.endsWith(replaced))
		return { start: range.start, end: range.start, text: range.text.slice(0, -replaced.length) };
	return replaced === '\n' && range.text.startsWith(replaced)
		? { start: range.end, end: range.end, text: range.text.slice(1) }
		: range;
}

/**
 * The paragraph markers after an edit that deletes paragraph breaks, as Visio 16 saves them: the
 * joined paragraph is formatted as the first one, unless nothing of the first one is left, and a
 * later paragraph that relied on a marker that went gets that marker itself.
 */
function paragraphMarkers(
	tokens: readonly Token[],
	text: string,
	ranges: readonly VisioTextRange[],
	name: 'pp' | 'tp',
): { dropped: ReadonlySet<Node>; added: { offset: number; node: Node }[] } {
	const dropped = new Set<Node>();
	const added: { offset: number; node: Node }[] = [];
	const markers = tokens.filter((token) => token.marker === name);
	let next = 0,
		range = 0,
		/** The marker the source has in effect, and the one the edited text has. */
		source: Element | undefined,
		active: Element | undefined;
	const joins = (index: number, start: number) => {
		const item = ranges[index];
		if (!item || item.start >= start) return false;
		const whole = item.start === 0 || text[item.start - 1] === '\n';
		return !!item.text || !whole || ranges[index - 1]?.end === item.start;
	};
	for (let start = 0; ;) {
		while (range < ranges.length && ranges[range]!.end < start) range++;
		const joined = joins(range, start);
		let marked = false;
		while (markers[next]?.start === start) {
			const node = markers[next++]!.node as Element;
			source = node;
			if (joined) dropped.add(node);
			else marked = true;
		}
		if (marked) active = source;
		else if (!joined && source && active !== source) {
			if (active?.getAttribute('IX') !== source.getAttribute('IX'))
				added.push({ offset: start, node: source.cloneNode(true) });
			active = source;
		}
		const newline = text.indexOf('\n', start);
		// A marker inside a paragraph (row zero of the tabs) stays where it is.
		const end = newline < 0 ? text.length + 1 : newline;
		while (next < markers.length && markers[next]!.start <= end)
			active = source = markers[next++]!.node as Element;
		if (newline < 0) return { dropped, added };
		start = newline + 1;
	}
}

/**
 * Source token surgery preserves marker nodes and stored row identities. The formats follow what
 * Visio 16 saves when the same characters are replaced: new text takes the format of the first
 * character it replaces, text after a new line break that of the character after it, and a marker
 * without text left to format goes (`record-visio-text-runs.ps1`).
 */
export function textRangeNodes(
	node: Element,
	edit: VisioTextRangesEdit,
): { changed: boolean; nodes: Node[] } {
	const { tokens, stored } = tokensOf(node);
	if (decodeVisioPlainText(stored) !== edit.expectedText)
		fail('EDIT_STALE_TEXT', 'Original text no longer matches the range command.');
	const changes = edit.ranges.filter(
		(range) => edit.expectedText.slice(range.start, range.end) !== range.text,
	);
	if (!changes.length) return { changed: false, nodes: [] };
	for (const token of tokens)
		if (token.field && changes.some((range) => range.start < token.end && range.end > token.start))
			fail(
				'UNSUPPORTED_TEXT_RANGE',
				'Text fields are atomic: edit the text around a field, not the field itself.',
			);
	const ranges = changes.map((range) => insertion(edit.expectedText, range));
	const starts: number[] = [],
		deltas: number[] = [];
	let delta = 0;
	for (const range of ranges) {
		starts.push(range.start + delta);
		delta += range.text.length - (range.end - range.start);
		deltas.push(delta);
	}
	// Deleting all of the text leaves an empty Text element without markers.
	if (!(edit.expectedText.length + delta)) return { changed: true, nodes: [] };
	/** Where `offset` lies in the edited text; characters that stay (`kept`) follow text inserted there. */
	const position = (offset: number, kept = false): number => {
		let low = 0,
			high = ranges.length;
		while (low < high) {
			const middle = (low + high) >>> 1;
			const { start, end } = ranges[middle]!;
			if (start < offset || (kept && end === offset)) low = middle + 1;
			else high = middle;
		}
		const index = low - 1;
		if (index < 0) return offset;
		const range = ranges[index]!;
		return offset <= range.end ? starts[index]! + range.text.length : offset + deltas[index]!;
	};
	const dropped = new Set<Node>();
	const output: Item[] = [];
	/** Where a paragraph gets a marker of its own: the text around it is split there. */
	const breaks: number[] = [];
	if (ranges.some((range) => edit.expectedText.slice(range.start, range.end).includes('\n')))
		for (const name of ['pp', 'tp'] as const) {
			const markers = paragraphMarkers(tokens, edit.expectedText, ranges, name);
			for (const marker of markers.dropped) dropped.add(marker);
			for (const { offset, node: marker } of markers.added) {
				breaks.push(offset);
				output.push({ position: position(offset), priority: 0, node: marker });
			}
		}
	breaks.sort((a, b) => a - b);
	let nextBreak = 0;
	const append = (token: Token, start: number, end: number) => {
		for (let from = start; from < end;) {
			while (breaks[nextBreak]! <= from) nextBreak++;
			const to = Math.min(end, breaks[nextBreak] ?? end);
			const part =
				from === token.start && to === token.end ? token.node : token.node.cloneNode(false);
			if (part !== token.node)
				part.nodeValue = (token.node.nodeValue ?? '').slice(from - token.start, to - token.start);
			output.push({ position: position(from, true), priority: 3, node: part });
			from = to;
		}
	};
	let first = 0;
	for (const token of tokens) {
		if (token.node.nodeType !== 3 && token.node.nodeType !== 4) {
			if (!dropped.has(token.node))
				output.push({
					position: position(token.start, token.field),
					priority: token.field ? 3 : 0,
					node: token.node,
				});
			continue;
		}
		let cursor = token.start;
		while (first < ranges.length && ranges[first]!.end <= cursor) first++;
		for (let index = first; index < ranges.length && ranges[index]!.start < token.end; index++) {
			const range = ranges[index]!;
			append(token, cursor, Math.min(token.end, range.start));
			cursor = Math.max(cursor, Math.min(token.end, range.end));
		}
		append(token, cursor, token.end);
	}
	for (let index = 0; index < ranges.length; index++) {
		const { text } = ranges[index]!;
		const line = text.indexOf('\n') + 1 || text.length;
		const insert = (at: number, priority: number, value: string) => {
			if (value)
				output.push({ position: at, priority, node: node.ownerDocument!.createTextNode(value) });
		};
		insert(starts[index]!, 2, text.slice(0, line));
		insert(starts[index]! + text.length, 1, text.slice(line));
	}
	output.sort((a, b) => a.position - b.position || a.priority - b.priority);
	const nodes: Node[] = [];
	// A marker replaced by another of its kind before any text formats nothing.
	const idle = new Map<string, Node>();
	for (const { node: item } of output) {
		const name = item.nodeType === 1 ? (item as Element).localName : undefined;
		if (name === undefined || name === 'fld') idle.clear();
		else {
			const previous = idle.get(name);
			if (previous) nodes.splice(nodes.lastIndexOf(previous), 1);
			idle.set(name, item);
		}
		nodes.push(item);
	}
	return { changed: true, nodes };
}
