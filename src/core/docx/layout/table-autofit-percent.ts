// AutoFit tables with percentage columns beside others, fitted to the grids Word saves
// (docx/__fixtures__/table-autofit/word-gap-widths.json and word-merged-widths.json):
//   - a percentage goes before a width in twips, which then only says how much room the column
//     needs; an automatic table is the narrowest one in which each share holds what it needs and
//     the other columns fit beside the shares, within the text column;
//   - from left to right each share is cut to what the ones before it leave of the whole;
//   - the other columns take the rest: automatic ones grow or shrink first, then those with a width
//     in twips, and the percentage columns give way last.
import type { AutofitColumn } from './table-autofit-distribute';

export interface PercentColumns {
	/** Twips, as everything here. */
	min: number[];
	/** The content's maximum, or the preferred width that takes its place. */
	need: number[];
	/** Shares of the table width, 0 for a column without one. */
	fractions: number[];
	/** Columns with a share, which merged cells can make 0. */
	shared: boolean[];
	/** Columns with a preferred width in twips that is not a mere need of a percentage column. */
	fixed: boolean[];
	/** Columns that only gaps cover, which Word drops. */
	dropped: boolean[];
}

const sum = (values: readonly number[]) => values.reduce((acc, value) => acc + value, 0);

/** The columns in twips when one of them has a share of the table width. */
export function percentColumns(
	columns: readonly AutofitColumn[],
	toTwips: (px: number) => number,
): PercentColumns | undefined {
	if (!columns.some((column) => column.preferredFraction)) return undefined;
	const min = columns.map((column) => toTwips(column.minPx));
	const fractions = columns.map((column) => column.preferredFraction ?? 0);
	const shared = columns.map((column) => column.preferredFraction !== undefined);
	return {
		min,
		need: columns.map((column, index) =>
			Math.max(min[index]!, toTwips(column.preferredPx ?? column.maxPx)),
		),
		fractions,
		shared,
		fixed: columns.map(({ preferredPx }, index) => preferredPx !== undefined && !shared[index]),
		dropped: columns.map(({ preferredPx }, index) => preferredPx === 0 && !shared[index]),
	};
}

/** The width that an automatic table needs for its shares and for the columns beside them. */
export function percentNeed({ min, need, fractions, shared }: PercentColumns): number {
	const others = sum(need.filter((_, index) => !shared[index]));
	const left = 1 - sum(fractions);
	return Math.max(
		sum(min),
		...need.map((width, index) => (fractions[index] ? width / fractions[index]! : 0)),
		others > 0 ? (left > 1e-6 ? others / left : Number.POSITIVE_INFINITY) : 0,
	);
}

/** Takes `over` from the widths in proportion to `weight`, none going below its minimum. */
function give(widths: number[], min: readonly number[], weight: readonly number[], over: number) {
	let left = over;
	// Each pass brings a column to its minimum or ends; the last twips of a very wide grid can stay.
	for (let pass = 0; pass < 64 && left > 1e-6; pass++) {
		const open = widths.map((width, index) => (width - min[index]! > 1e-6 ? weight[index]! : 0));
		const total = sum(open);
		if (!(total > 0)) return;
		const by = left;
		for (const [index, part] of open.entries()) {
			if (!part) continue;
			const taken = Math.min((by * part) / total, widths[index]! - min[index]!);
			widths[index]! -= taken;
			left -= taken;
		}
	}
}

/** The columns beside the shares in the `rest` of the table: wider or narrower than they need. */
function otherWidths(
	{ min, need, fixed }: PercentColumns,
	others: readonly boolean[],
	rest: number,
): number[] {
	const pick = (values: readonly number[], wanted: (index: number) => boolean) =>
		values.map((value, index) => (others[index] && wanted(index) ? value : 0));
	const automatic = (index: number) => !fixed[index];
	const all = () => true;
	const needed = pick(need, all);
	const least = pick(min, all);
	const extra = rest - sum(needed);
	if (extra >= 0) {
		// Automatic columns grow, or those with a width in twips when there are no others.
		const grows = others.some((other, index) => other && automatic(index)) ? automatic : all;
		const weight = pick(need, grows);
		const total = sum(weight);
		const count = others.filter((other, index) => other && grows(index)).length;
		return needed.map((value, index) => {
			if (!others[index] || !grows(index)) return value;
			return value + extra * (total > 0 ? weight[index]! / total : 1 / count);
		});
	}
	if (sum(least) >= rest) return least;
	// Automatic columns shrink to their minimum before those with a width in twips do.
	const keepsFixed = sum(pick(need, (index) => fixed[index]!)) + sum(pick(min, automatic)) <= rest;
	const shrinks = (index: number) => fixed[index] !== keepsFixed;
	const kept = keepsFixed ? needed : least;
	const low = sum(pick(min, shrinks));
	const high = sum(pick(need, shrinks));
	const room = rest - sum(pick(kept, (index) => !shrinks(index))) - low;
	const factor = high > low ? room / (high - low) : 0;
	return kept.map((value, index) =>
		shrinks(index) ? least[index]! + (needed[index]! - least[index]!) * factor : value,
	);
}

/** Column widths for a table `width` wide, which is more than all the minimums. */
export function percentWidths(columns: PercentColumns, width: number): number[] {
	const { min, fractions, shared, dropped } = columns;
	const others = shared.map((share, index) => !share && !dropped[index]);
	let whole = 1;
	const cut = fractions.map((fraction) => {
		const share = Math.min(fraction, whole);
		whole -= share;
		return share;
	});
	// Shares of less than the whole table grow in proportion when no other column takes the rest.
	const parts = others.includes(true) ? 1 : sum(cut);
	const shares = cut.map((share) => (share * width) / parts);
	const lift = sum(
		shares.map((share, index) => (shared[index] ? Math.max(0, min[index]! - share) : 0)),
	);
	// A share below its minimum takes its room from the other columns in equal parts when one of
	// them is a share above its own, and otherwise leaves them less to divide.
	const even = lift > 0 && shares.some((share, index) => shared[index] && share > min[index]!);
	const beside = otherWidths(columns, others, width - sum(shares) - (even ? 0 : lift));
	const widths = min.map((value, index) => {
		if (others[index]) return beside[index]!;
		return shared[index] ? Math.max(value, shares[index]!) : 0;
	});
	const over = sum(widths) - width;
	const equal = even ? Math.min(over, lift) : 0;
	// Other columns that are at their minimum take theirs from the shares, by their size.
	give(widths, min, shares, over - equal);
	give(
		widths,
		min,
		widths.map((value) => Number(value > 0)),
		equal,
	);
	return widths;
}
