/**
 * What a `lin` run takes up, apart from its items' own sizes. Each rule is read off the drawings
 * PowerPoint caches for its built-in layouts (650 x 400pt frames).
 */
import { compositeRatio } from './composite-ratio';
import type { EngineNode } from './engine-node';
import type { Size } from './preferred-size';
import { canGrow } from './text-grow';

/** A run's items as they come out of one evaluation of its node's constraints. */
export interface RunMeasure {
	sizes: Size[];
	total: number;
	cross: number;
	spacing: number;
	/** Room before the first item for one a negative spacer steps back past it. */
	lead: number;
}

export interface RunSpan {
	/** From the run's first edge to its last. */
	total: number;
	/** How far an item starts before the first one, when a negative spacer steps back past it. */
	lead: number;
}

/**
 * The span of items of `lengths` laid one after another. With a negative spacer the last item may
 * end before an earlier one does: "Stacked List"'s items are a list, a step back of 1.15 and a
 * circle of 0.5, and the lists, not the circles, end the 650pt row.
 */
export function runSpan(lengths: readonly number[], spacing: number): RunSpan {
	let cursor = 0;
	let first = 0;
	let last = 0;
	for (const length of lengths) {
		if (length > 0) {
			first = Math.min(first, cursor);
			last = Math.max(last, cursor + length);
		}
		cursor += length + spacing;
	}
	const sum = lengths.length > 0 ? cursor - spacing : 0;
	return lengths.some((length) => length < 0)
		? { total: Math.max(sum, last - first), lead: 0 - first }
		: { total: sum, lead: 0 };
}

/**
 * The size an item takes in the run:
 * - a `composite` with an aspect (`ar`) only takes the box of that aspect ("Picture Lineup"'s
 *   columns are 200 x 400pt side by side, not a third of the row each);
 * - an item that may grow without limit across the run is no thicker than the run ("Accent
 *   Process" declares its columns 1000 times as tall as wide, and only the row's length sizes them).
 */
export function runItemSize(
	child: EngineNode,
	size: Size,
	horizontal: boolean,
	across: number,
): Size {
	let { w, h } = size;
	if (across > 0 && canGrow(child, horizontal ? 'h' : 'w')) {
		if (horizontal) h = Math.min(h, across);
		else w = Math.min(w, across);
	}
	const ratio = child.alg.type === 'composite' ? compositeRatio(child) : undefined;
	if (ratio === undefined || !(w > 0) || !(h > 0) || !Number.isFinite(w + h)) return { w, h };
	const width = Math.min(w, h * ratio);
	return { w: width, h: width / ratio };
}

/**
 * Shrinking a run without a rule for its items' length shrinks the literal lengths in it too:
 * "Vertical Chevron List"'s -14.88mm steps are cached at -15.1pt where its chevrons are 0.36 of the
 * frame. With such a rule only the ruled items give way ("Basic Chevron Process" keeps its -6mm).
 */
export function scaleLiteralLengths(node: EngineNode, horizontal: boolean, scale: number): void {
	const type = horizontal ? 'w' : 'h';
	if (scale >= 1 || node.rules.some((rule) => rule.type === type && rule.for !== 'self')) return;
	for (const constraint of node.constraints) {
		if (
			constraint.type !== type ||
			constraint.for !== 'ch' ||
			constraint.refType !== 'none' ||
			!constraint.hasVal
		)
			continue;
		for (const child of node.children) {
			if (constraint.forName && child.name !== constraint.forName) continue;
			const value = child.values.get(type);
			if (value !== undefined) child.values.set(type, value * scale);
		}
	}
}

/** Whether `node` itself sizes its items along `type`, so its own reference can shrink them. */
const sizesItems = (node: EngineNode, type: 'w' | 'h'): boolean =>
	node.constraints.some((entry) => entry.for !== 'self' && entry.type === type);

/**
 * `run` brought inside the node where an ancestor sized its items ("Lined List" gives every nested
 * row the height of its column). Those do not follow the node's own reference, so a run of several
 * shares the room out in proportion, and none is thicker than the node.
 */
export function withinInherited(
	node: EngineNode,
	box: { w: number; h: number },
	horizontal: boolean,
	run: RunMeasure,
): RunMeasure {
	const along = horizontal ? box.w : box.h;
	const across = horizontal ? box.h : box.w;
	const inherited = (type: 'w' | 'h') => node.parent !== undefined && !sizesItems(node, type);
	const long = along > 0 && run.total > along * 1.001 && inherited(horizontal ? 'w' : 'h');
	const thick = across > 0 && run.cross > across * 1.001 && inherited(horizontal ? 'h' : 'w');
	if (!long && !thick) return run;
	const factor = long ? along / run.total : 1;
	const limit = thick ? across : Infinity;
	return {
		sizes: run.sizes.map(({ w, h }) =>
			horizontal
				? { w: w * factor, h: Math.min(h, limit) }
				: { w: Math.min(w, limit), h: h * factor },
		),
		total: run.total * factor,
		lead: run.lead * factor,
		spacing: run.spacing * factor,
		cross: Math.min(run.cross, limit),
	};
}
