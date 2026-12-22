import { TextSelection, type Selection } from 'prosemirror-state';
import type { Node } from 'prosemirror-model';
import { Mapping, type Mappable, type MapResult, type ReplaceStep } from 'prosemirror-transform';

/** Where a tracked replay put the content a step inserts, after `steps` steps of the replay. */
interface Inserted {
	from: number;
	to: number;
	steps: number;
}

/**
 * The selection an edit left on its new content (Change Case does), in the document that Track
 * Changes makes of that edit: on the new content, not on the old one that stays there as deleted.
 * `steps` are the steps of the edit, `inserted` where the replay `replayed` put the content of each.
 * Undefined for a caret, which follows the edit by itself.
 */
export function replayedSelection(
	selection: Selection,
	doc: Node,
	steps: readonly ReplaceStep[],
	inserted: readonly (Inserted | undefined)[],
	replayed: Mapping,
): Selection | undefined {
	const single = selection instanceof TextSelection;
	if (selection.empty || (!single && selection.ranges.length < 2)) return undefined;
	const edit = new Mapping(steps.map((step) => step.getMap()));
	const back = edit.invert();
	const starts = new Map<number, number>();
	const ends = new Map<number, number>();
	steps.forEach((step, index) => {
		const place = inserted[index];
		if (!place) return;
		const [later, after] = [edit.slice(index + 1), replayed.slice(place.steps)];
		starts.set(later.map(step.from, 1), after.map(place.from, 1));
		ends.set(later.map(step.from + step.slice.size, -1), after.map(place.to, -1));
	});
	const map = (pos: number, assoc = 1): number =>
		(assoc < 0 ? ends : starts).get(pos) ?? replayed.map(back.map(pos, assoc), assoc);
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
