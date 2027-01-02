// Preferred widths of merged cells in an AutoFit table, fitted to the grids Word saves
// (docx/__fixtures__/table-autofit/word-merged-widths.json). The standard only says that a merged
// cell counts (ECMA-376 17.18.87); Word goes through them by their last column:
//   - after columns that all have a preferred width in twips, the last one gets what the merged cell
//     leaves of its own, and with it a preferred width where it had none;
//   - otherwise, also when the last one has a percentage, the columns share the width in proportion
//     to what they need;
//   - what the percentages of the columns leave of a percentage is shared by the columns without
//     one in the same way, or goes to the last column when all have one. When it leaves nothing, those
//     columns have a percentage of 0: they only get the room of their longest word.
// A merged cell narrower than the columns before its last one changes nothing.
import type { AutofitColumn } from './table-autofit-distribute';

/** A merged cell, or a gap over several columns, with its preferred width. */
export interface PreferredSpan {
	start: number;
	/** The column after its last one. */
	end: number;
	widthPx?: number | undefined;
	/** A share of the table width. */
	fraction?: number | undefined;
}

/** Word keeps percentages in fiftieths of a percent. */
const FIFTIETHS = 5000;

/** What a column needs: its preferred width, or its text without wrapping. */
export const needPx = (column: AutofitColumn): number => column.preferredPx ?? column.maxPx;

function applyWidth(covered: AutofitColumn[], widthPx: number): void {
	const last = covered.at(-1)!;
	const before = covered.slice(0, -1);
	if (
		!last.preferredFraction &&
		before.every((column) => column.preferredPx !== undefined && !column.preferredFraction)
	) {
		const left = widthPx - before.reduce((sum, column) => sum + column.preferredPx!, 0);
		if (left > 0) last.preferredPx = Math.max(needPx(last), left);
		return;
	}
	const total = covered.reduce((sum, column) => sum + needPx(column), 0);
	if (widthPx <= total) return;
	for (const column of covered) {
		const share = total > 0 ? (widthPx * needPx(column)) / total : widthPx / covered.length;
		if (column.preferredPx !== undefined) column.preferredPx = share;
		else column.maxPx = share;
	}
}

function applyFraction(covered: AutofitColumn[], fraction: number): void {
	const left = fraction - covered.reduce((sum, column) => sum + (column.preferredFraction ?? 0), 0);
	const open = covered.filter((column) => column.preferredFraction === undefined);
	if (left <= 1e-6) {
		for (const column of open) column.preferredFraction = 0;
		return;
	}
	if (!open.length) {
		covered.at(-1)!.preferredFraction! += left;
		return;
	}
	const total = open.reduce((sum, column) => sum + needPx(column), 0);
	for (const column of open) {
		const share = left * (total > 0 ? needPx(column) / total : 1 / open.length);
		column.preferredFraction = Math.floor(share * FIFTIETHS + 1e-6) / FIFTIETHS;
	}
}

/** Gives the columns what the preferred widths of the merged cells over them ask for. */
export function applyPreferredSpans(columns: AutofitColumn[], spans: PreferredSpan[]): void {
	// Tables repeat one merged cell on many rows: each distinct one counts once.
	const seen = new Set<string>();
	for (const span of spans.sort((a, b) => a.end - b.end)) {
		const key = `${span.start}:${span.end}:${span.widthPx}:${span.fraction}`;
		if (seen.has(key) || span.end > columns.length) continue;
		seen.add(key);
		const covered = columns.slice(span.start, span.end);
		if (span.widthPx !== undefined) applyWidth(covered, span.widthPx);
		else if (span.fraction) applyFraction(covered, span.fraction);
	}
}
