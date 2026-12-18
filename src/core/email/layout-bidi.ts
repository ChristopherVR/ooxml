// Lines ordered for display: the bidirectional levels of a paragraph are resolved once over its
// whole text, its lines are broken in reading order, then the pieces of each line are put in
// visual order and the right-to-left ones marked. A paragraph without right-to-left text is
// returned as it is.

import { bidiVisualOrder } from '../text/bidi';
import type { BidiDirection } from '../text/bidi';
import { bidiLevels, firstStrongDirection } from '../text/bidi-levels';
import { needsBidi } from '../text/bidi-scan';
import type { Run } from './layout-ops';
import type { Item, Placed, TextMeasure } from './layout-text';

/** Stands for a picture or a space of a set width: a neutral character (UAX #9). */
const OBJECT = '\ufffc';

export interface BidiParagraph {
	items: readonly Item[];
	direction: BidiDirection;
	/** A line broken from `items`, in display order. */
	order(line: Placed[]): Placed[];
}

/**
 * `items` prepared for ordering. Without a `direction`, the first strong character decides, as it
 * does for a message shown with `dir="auto"`.
 */
export function bidiParagraph(
	flow: TextMeasure,
	items: readonly Item[],
	direction?: BidiDirection,
): BidiParagraph {
	const plain = items.every((item) => item.kind === 'atom' || !needsBidi(item.run.text));
	if (plain && direction !== 'rtl')
		return { items, direction: direction ?? 'ltr', order: (line) => line };
	let text = '';
	const placed = items.map((item): Item => {
		const offset = text.length;
		text += item.kind === 'atom' ? OBJECT : item.run.text;
		return item.kind === 'atom'
			? { ...item, offset }
			: { kind: 'text', run: { ...item.run, offset } };
	});
	const base = direction ?? firstStrongDirection(text) ?? 'ltr';
	// A forced line break ends a bidirectional paragraph.
	const levels = new Uint8Array(text.length);
	let from = 0;
	for (const part of text.split('\n')) {
		levels.set(bidiLevels(part, base), from);
		from += part.length + 1;
	}
	return { items: placed, direction: base, order: (line) => orderLine(flow, line, levels) };
}

function orderLine(flow: TextMeasure, line: Placed[], levels: Uint8Array): Placed[] {
	const pieces: { level: number; placed: Placed }[] = [];
	for (const placed of line) {
		const { item } = placed;
		if (item.kind === 'atom') {
			pieces.push({ level: levels[item.offset ?? 0]!, placed });
			continue;
		}
		const { text, offset = 0 } = item.run;
		for (let from = 0; from < text.length;) {
			const level = levels[offset + from]!;
			let to = from + 1;
			while (to < text.length && levels[offset + to] === level) to++;
			const run: Run = { ...item.run, text: text.slice(from, to), offset: offset + from };
			if (level % 2) run.rtl = true;
			pieces.push({ level, placed: { item: { kind: 'text', run }, width: flow.measure(run) } });
			from = to;
		}
	}
	return bidiVisualOrder(pieces.map(({ level }) => level)).map((index) => pieces[index]!.placed);
}
