/**
 * Real Word lists from typed markers: paragraphs that start with a bullet or a number become list
 * items (the marker text removed), consecutive items form a list whose levels come from the
 * markers' indents (or the parts of a dotted number), and a numbered list interrupted by other
 * paragraphs goes on with the same numbering when its numbers do.
 */
import type { Fragment } from './lines';
import { formatMarker, markerOf, type ListFormat, type ListMarker } from './list-markers';
import type { ParagraphBlock } from './paragraphs';
import type { TableBlock } from './tables';

export interface ListItem {
	numId: number;
	level: number;
	mark: Fragment;
}

export interface ListLevel {
	format: ListFormat;
	/** `w:lvlText`: the bullet glyph, or the number pattern ("%1.", "(%2)", "%1.%2"). */
	text: string;
	/** The font of a bullet glyph. */
	font?: string;
	start: number;
	/** Points from the text area's left edge to the text, and from the marker to the text. */
	left: number;
	hanging: number;
}

export interface ListDefinition {
	numId: number;
	/** Levels 0 to 8; unset levels get defaults. */
	levels: (ListLevel | undefined)[];
}

const isBlock = (block: { kind: string }): block is ParagraphBlock => block.kind === 'paragraph';
const isTable = (block: { kind: string }): block is TableBlock => block.kind === 'table';

/** The paragraph's text area left edge, from its first line and indents. */
const base = (block: ParagraphBlock) => block.lines[0]!.left - block.indentLeft - block.firstLine;

/** The marker of a list item paragraph, when the paragraph is one. */
function candidate(block: ParagraphBlock): ListMarker | undefined {
	if (block.heading || (block.align !== 'left' && block.align !== 'both')) return undefined;
	return markerOf(block.lines[0]!);
}

function supported(
	block: ParagraphBlock,
	marker: ListMarker,
	neighbours: (ListMarker | undefined)[],
) {
	if (marker.strong) return true;
	const size = block.lines[0]!.size;
	if (marker.gap >= 0.6 * size) return true;
	const second = block.lines[1];
	if (second && second.left > marker.x + 2 && Math.abs(second.left - marker.textX) < 3) return true;
	const like = (other: ListMarker | undefined) =>
		other?.format === marker.format && Math.abs(other.x - marker.x) < 3;
	if (block.lines.length === 1) return neighbours.some(like);
	// A longer item typed with a space after its marker, its lines wrapping back under the marker:
	// an item when the paragraph next to it starts with the same marker at the same place.
	return neighbours.some(
		(other) =>
			like(other) &&
			other!.suffix === marker.suffix &&
			other!.prefix === marker.prefix &&
			other!.bullet?.char === marker.bullet?.char,
	);
}

const BULLETS: Record<string, [string, string]> = {
	'\u2022': ['\uf0b7', 'Symbol'],
	'\u00b7': ['\uf0b7', 'Symbol'],
	'\u2219': ['\uf0b7', 'Symbol'],
	'\u25cf': ['\uf0b7', 'Symbol'],
	o: ['o', 'Courier New'],
	'\u25aa': ['\uf0a7', 'Wingdings'],
	'\u25a0': ['\uf0a7', 'Wingdings'],
	'\u27a2': ['\uf0d8', 'Wingdings'],
	'\u2713': ['\uf0fc', 'Wingdings'],
	'\u2714': ['\uf0fc', 'Wingdings'],
};

function levelOf(marker: ListMarker, level: number, left: number): ListLevel {
	const hanging = Math.max(0, marker.textX - marker.x);
	if (marker.format === 'bullet') {
		const glyph = marker.bullet!;
		const [text, font] = BULLETS[glyph.char] ?? [glyph.char, glyph.font];
		return { format: 'bullet', text, font, start: 1, left, hanging };
	}
	const parts =
		marker.depth > 1
			? Array.from({ length: marker.depth }, (_, at) => `%${level - marker.depth + at + 2}`).join(
					'.',
				)
			: `%${level + 1}`;
	return {
		format: marker.format,
		text: `${marker.prefix}${parts}${marker.suffix}`,
		start: marker.value,
		left,
		hanging,
	};
}

/** Removes the first `count` characters of a paragraph's text (the typed marker). */
function strip(block: ParagraphBlock, count: number): void {
	while (count > 0 && block.fragments.length) {
		const first = block.fragments[0]!;
		if (first.text.length <= count) {
			count -= first.text.length;
			block.fragments.shift();
		} else {
			first.text = first.text.slice(count);
			count = 0;
		}
	}
	while (block.fragments.length && !block.fragments[0]!.text.trim()) block.fragments.shift();
	if (block.fragments[0]) block.fragments[0].text = block.fragments[0].text.trimStart();
}

/** Previews the label Word will draw and advances the counters only when it matches the PDF. */
function nextCounters(
	definition: ListDefinition,
	previous: number[],
	level: number,
	proposed: ListLevel,
	marker: ListMarker,
): number[] | undefined {
	const item = definition.levels[level] ?? proposed;
	if (item.format !== proposed.format || item.text !== proposed.text) return undefined;
	const next = Array.from({ length: level + 1 }, (_, at) => {
		const value = previous[at];
		if (at === level) return value === undefined ? item.start : value + 1;
		return value ?? definition.levels[at]?.start ?? 1;
	});
	if (marker.format === 'bullet') return next;
	const label = item.text.replace(/%([1-9])/g, (_, digit: string) => {
		const at = Number(digit) - 1;
		return formatMarker(
			at === level ? item.format : (definition.levels[at]?.format ?? 'decimal'),
			next[at] ?? 1,
		);
	});
	return label === marker.label ? next : undefined;
}

/**
 * Makes the list item paragraphs of `blocks` (in document order) Word list items and returns the
 * list definitions their `list` refers to. The paragraphs of table cells are lists of their own,
 * cell by cell, numbered on from a list in a cell before when their numbers go on.
 */
export function assignLists(
	blocks: { kind: string }[],
	definitions: ListDefinition[] = [],
	counters = new Map<number, number[]>(),
): ListDefinition[] {
	const paragraphs = blocks.map((block) => (isBlock(block) ? block : undefined));
	const markers = paragraphs.map((block) => (block ? candidate(block) : undefined));
	// Numbers that follow each other ("1°" ... "2°", "a)" ... "b)") at the same place make items even
	// with other paragraphs between them, typed with a plain space after the number.
	const SEQUENCE_REACH = 30;
	const inSequence = (marker: ListMarker, at: number) =>
		marker.format !== 'bullet' &&
		markers.some((other, index) => {
			if (!other || index === at || Math.abs(index - at) > SEQUENCE_REACH) return false;
			const step = index < at ? -1 : 1;
			return (
				other.format === marker.format &&
				other.prefix === marker.prefix &&
				other.suffix === marker.suffix &&
				other.depth === marker.depth &&
				Math.abs(other.x - marker.x) < 3 &&
				other.value === marker.value + step
			);
		});
	const items = markers.map((marker, at) =>
		marker &&
		(supported(paragraphs[at]!, marker, [markers[at - 1], markers[at + 1]]) ||
			inSequence(marker, at))
			? marker
			: undefined,
	);
	let at = 0;
	while (at < blocks.length) {
		if (!items[at]) {
			const block = blocks[at]!;
			if (isTable(block))
				for (const cell of [...block.cells].sort((a, b) => a.row - b.row || a.col - b.col))
					assignLists(cell.blocks, definitions, counters);
			at++;
			continue;
		}
		// A run of items; paragraphs indented under an item (its further paragraphs) stay in it.
		const run: number[] = [];
		let end = at;
		while (end < blocks.length) {
			const block = paragraphs[end];
			if (!block) break;
			if (items[end]) run.push(end);
			else {
				const indent = Math.min(...run.map((index) => items[index]!.textX));
				if (Math.min(...block.lines.map((line) => line.left)) < indent - 2) break;
			}
			end++;
		}
		const xs = [...new Set(run.map((index) => Math.round(items[index]!.x)))].sort((a, b) => a - b);
		const steps: number[] = [];
		for (const x of xs) if (!steps.length || x - steps[steps.length - 1]! > 4) steps.push(x);
		const levelFor = (marker: ListMarker) =>
			Math.min(
				8,
				marker.depth > 1
					? marker.depth - 1
					: Math.max(0, steps.filter((step) => marker.x >= step - 4).length - 1),
			);
		let definition: ListDefinition | undefined;
		for (const index of run) {
			const block = paragraphs[index]!;
			const marker = items[index]!;
			const level = levelFor(marker);
			const left = marker.textX - base(block);
			const proposed = levelOf(marker, level, left);
			const mark = block.fragments.find((fragment) => fragment.text.trim());
			if (!mark) continue;
			const matches = (candidate: ListDefinition) =>
				nextCounters(candidate, counters.get(candidate.numId) ?? [], level, proposed, marker);
			let next = definition && matches(definition);
			if (!next && marker.format !== 'bullet') {
				for (let at = definitions.length - 1; at >= 0; at--) {
					const candidate = definitions[at]!;
					next = matches(candidate);
					if (next) {
						definition = candidate;
						break;
					}
				}
			}
			if (!next) {
				const candidate: ListDefinition = { numId: definitions.length + 1, levels: [] };
				// Start a new sequence at the full number visible in the PDF.
				marker.parts?.slice(0, -1).forEach((start, ancestor) => {
					candidate.levels[ancestor] = {
						...proposed,
						start,
						text: `%${ancestor + 1}.`,
					};
				});
				next = nextCounters(candidate, [], level, proposed, marker);
				if (next) {
					definition = candidate;
					definitions.push(candidate);
				}
			}
			if (definition && next) {
				definition.levels[level] ??= proposed;
				counters.set(definition.numId, next);
				block.list = { numId: definition.numId, level, mark: { ...mark } };
				strip(block, marker.length);
				// The level draws the bullet in its own font; the paragraph mark keeps the text's.
				// With the bullet's font (Courier New, Wingdings, an East Asian font) the mark would
				// set the height of the item's last line.
				const text = block.fragments.find((fragment) => fragment.text.trim());
				const level0 = definition.levels[level];
				if (level0?.format === 'bullet' && level0.font && text)
					block.list.mark.font = {
						...text.font,
						bold: mark.font.bold,
						italic: mark.font.italic,
					};
			}
			const rest = block.lines.slice(1).filter((line) => line.text.trim());
			if (
				block.list &&
				marker.textX - marker.x > 3 &&
				rest.length &&
				rest.every((line) => Math.abs(line.left - marker.x) < 3)
			) {
				// The item's next lines go back under its marker: no hanging indent, a tab stop after
				// the marker. A hanging indent would wrap every line of it narrower.
				block.indentLeft = marker.x - base(block);
				block.firstLine = 0;
				(block.tabs ??= []).push({ position: left, align: 'left' });
			} else {
				block.indentLeft = left;
				block.firstLine = -(marker.textX - marker.x);
			}
		}
		at = end;
	}
	return definitions;
}
