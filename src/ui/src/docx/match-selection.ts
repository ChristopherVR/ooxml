// Every match of a search selected at once. The state holds one range per match, so what works on
// a selection's ranges (character and paragraph formatting, deleting, typing over it) reaches them
// all, as after Word's Find In.
import { Fragment, Slice, type Node } from 'prosemirror-model';
import {
	Plugin,
	Selection,
	SelectionRange,
	TextSelection,
	type SelectionBookmark,
} from 'prosemirror-state';
import type { Mappable } from 'prosemirror-transform';
import { Decoration, DecorationSet } from 'prosemirror-view';

interface Range {
	readonly from: number;
	readonly to: number;
}

function matchBookmark(ranges: readonly Range[], anchor: number): SelectionBookmark {
	return {
		map(mapping) {
			const mapped = ranges.flatMap((range) => {
				const from = mapping.map(range.from, 1);
				const to = mapping.map(range.to, -1);
				return from < to ? [{ from, to }] : [];
			});
			return matchBookmark(mapped, mapping.map(anchor));
		},
		resolve(doc) {
			const kept = ranges.filter(({ from, to }) => from < to && to <= doc.content.size);
			return kept.length
				? matchSelection(doc, kept)
				: Selection.near(doc.resolve(Math.min(anchor, doc.content.size)));
		},
	};
}

export class MatchSelection extends Selection {
	/** The browser shows one range at most; `matchSelectionPlugin` draws them all alike. */
	override visible = false;

	override eq(other: Selection): boolean {
		return (
			other instanceof MatchSelection &&
			this.ranges.length === other.ranges.length &&
			this.ranges.every(
				(range, index) =>
					range.$from.pos === other.ranges[index]?.$from.pos &&
					range.$to.pos === other.ranges[index]?.$to.pos,
			)
		);
	}

	override map(doc: Node, mapping: Mappable): Selection {
		return this.getBookmark().map(mapping).resolve(doc);
	}

	override getBookmark(): SelectionBookmark {
		return matchBookmark(
			this.ranges.map(({ $from, $to }) => ({ from: $from.pos, to: $to.pos })),
			this.anchor,
		);
	}

	/** Copying gives each match in a paragraph of its own. */
	override content(): Slice {
		const blocks: Node[] = [];
		for (const { $from, $to } of this.ranges)
			$from.doc.slice($from.pos, $to.pos, true).content.descendants((node) => {
				if (!node.isTextblock) return true;
				blocks.push(node);
				return false;
			});
		return new Slice(Fragment.from(blocks), 0, 0);
	}

	override toJSON() {
		return {
			type: 'dve-matches',
			ranges: this.ranges.map(({ $from, $to }) => [$from.pos, $to.pos]),
		};
	}

	static override fromJSON(doc: Node, json: unknown): Selection {
		const values = json && typeof json === 'object' && 'ranges' in json ? json.ranges : null;
		if (!Array.isArray(values) || !values.length)
			throw new RangeError('Invalid selection of matches');
		let last = 0;
		return matchSelection(
			doc,
			values.map((pair: unknown) => {
				if (!Array.isArray(pair) || pair.length !== 2 || !pair.every(Number.isSafeInteger))
					throw new RangeError('Invalid range in a selection of matches');
				const [from, to] = pair as [number, number];
				if (from < last || from >= to || to > doc.content.size)
					throw new RangeError('Invalid range in a selection of matches');
				last = to;
				return { from, to };
			}),
		);
	}
}
Selection.jsonID('dve-matches', MatchSelection);

/** Selects `ranges` (in document order, none empty); one range is an ordinary text selection. */
export function matchSelection(doc: Node, ranges: readonly Range[]): Selection {
	const [first] = ranges;
	if (!first) return Selection.atStart(doc);
	if (ranges.length === 1) return TextSelection.create(doc, first.from, first.to);
	return new MatchSelection(
		doc.resolve(first.from),
		doc.resolve(first.to),
		ranges.map(({ from, to }) => new SelectionRange(doc.resolve(from), doc.resolve(to))),
	);
}

export function matchSelectionPlugin(): Plugin {
	let last: { selection: MatchSelection; decorations: DecorationSet } | undefined;
	return new Plugin({
		props: {
			decorations({ selection, doc }) {
				if (!(selection instanceof MatchSelection)) return (last = undefined);
				if (last?.selection !== selection)
					last = {
						selection,
						decorations: DecorationSet.create(
							doc,
							selection.ranges.map(({ $from, $to }) =>
								Decoration.inline($from.pos, $to.pos, { class: 'dve-selected-match' }),
							),
						),
					};
				return last.decorations;
			},
		},
	});
}
