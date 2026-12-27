import { NodeSelection, TextSelection, type Selection } from 'prosemirror-state';
import type { Node } from 'prosemirror-model';
import { Mapping, type Mappable, type MapResult, type ReplaceStep } from 'prosemirror-transform';

/** Where a tracked replay put the content a step inserts, after `steps` steps of the replay. */
interface Inserted {
	from: number;
	to: number;
	steps: number;
}

/**
 * Places in the document an edit made, in the document that Track Changes makes of that edit.
 * `steps` are the steps of the edit, `inserted` where the replay `replayed` put the content of each.
 */
export class ReplayMap {
	readonly #edit: Mapping;
	readonly #back: Mapping;
	readonly #replayed: Mapping;
	readonly #starts = new Map<number, number>();
	readonly #ends = new Map<number, number>();

	constructor(
		steps: readonly ReplaceStep[],
		inserted: readonly (Inserted | undefined)[],
		replayed: Mapping,
	) {
		this.#edit = new Mapping(steps.map((step) => step.getMap()));
		this.#back = this.#edit.invert();
		this.#replayed = replayed;
		steps.forEach((step, index) => {
			const place = inserted[index];
			if (!place) return;
			const [later, after] = [this.#edit.slice(index + 1), replayed.slice(place.steps)];
			this.#starts.set(later.map(step.from, 1), after.map(place.from, 1));
			this.#ends.set(later.map(step.from + step.slice.size, -1), after.map(place.to, -1));
		});
	}

	/** Where `pos`, after `steps` steps of the edit, is at its end. */
	forward(pos: number, steps: number, assoc: number): number {
		return this.#edit.slice(steps).map(pos, assoc);
	}

	/** The start (`assoc` 1) or end (-1) of content in the tracked document. */
	map(pos: number, assoc = 1): number {
		const known = (assoc < 0 ? this.#ends : this.#starts).get(pos);
		return known ?? this.#replayed.map(this.#back.map(pos, assoc), assoc);
	}
}

/**
 * The selection an edit left on its new content (Change Case does, or a moved picture), in the document that Track
 * Changes makes of that edit: on the new content, not on the old one that stays there as deleted.
 * Undefined for a caret, which follows the edit by itself.
 */
export function replayedSelection(
	selection: Selection,
	doc: Node,
	places: ReplayMap,
): Selection | undefined {
	if (selection instanceof NodeSelection) {
		const pos = places.map(selection.from);
		return doc.nodeAt(pos)?.type === selection.node.type
			? NodeSelection.create(doc, pos)
			: undefined;
	}
	const single = selection instanceof TextSelection;
	if (selection.empty || (!single && selection.ranges.length < 2)) return undefined;
	const map = (pos: number, assoc?: number) => places.map(pos, assoc);
	if (single) {
		const [from, to] = [map(selection.from, 1), map(selection.to, -1)];
		if (from >= to) return undefined;
		const [$from, $to] = [doc.resolve(from), doc.resolve(to)];
		return selection.anchor <= selection.head
			? TextSelection.between($from, $to)
			: TextSelection.between($to, $from);
	}
	const place: Mappable = {
		map,
		// The content is there, so none of these places was deleted.
		mapResult: (pos, assoc): MapResult => ({
			pos: map(pos, assoc),
			deleted: false,
			deletedBefore: false,
			deletedAfter: false,
			deletedAcross: false,
		}),
	};
	return selection.map(doc, place);
}
