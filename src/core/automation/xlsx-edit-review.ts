import { formatAddress, formatRange, rangeContains } from '../xlsx/address';
import { compareWorkbooks } from '../xlsx/compare/compare';
import type { CellDifference } from '../xlsx/compare/types';
import type { CellValue, Workbook } from '../xlsx/model';
import { loadXlsx } from '../xlsx/read/load';
import { createEditProposal } from './proposal';
import { follow, namedBy, shiftOf, type NamedCells } from './xlsx-edit-places';
import { followWatched, settleSteps, watchedBy } from './xlsx-edit-results';
import { takeStep, type XlsxEditStep } from './xlsx-edit-step';
import { runXlsxEdits, type XlsxEdit, type XlsxFormulaOptions } from './xlsx-edits';
import type { XlsxEditProposal } from './xlsx-proposal';
import { automationWorkbookOptions } from './xlsx-save';

export type { XlsxEditStep, XlsxReviewedCell } from './xlsx-edit-step';

export interface XlsxEditEffect {
	sheet: string;
	address: string;
	before: CellValue;
	after: CellValue;
}

export interface XlsxEditReviewOptions extends XlsxFormulaOptions {
	/** Lost cells listed per edit (default 20); `lostCount` counts them all. */
	maxLost?: number;
	/** Differences looked at for `effects` (default 1000), without the cells the edits name. */
	maxDifferences?: number;
}

export interface XlsxEditReview {
	/** Pass it to `applyXlsxProposal` once these edits are approved. */
	proposal: XlsxEditProposal;
	/** One per edit, in order. */
	steps: XlsxEditStep[];
	/**
	 * Cells whose value changes although no edit names them (formulas that recalculate, spilled
	 * ranges). A cell that only moved with its row, column or sheet is not one.
	 */
	effects: XlsxEditEffect[];
	/** There were more differences than `maxDifferences`. */
	truncated: boolean;
	warnings: string[];
}

/**
 * The workbook before the edits, with only its rows, columns and sheets put where the edits put
 * them and every value as it was, so a comparison by address sees what changed, not what moved.
 */
async function alignedOriginal(bytes: Uint8Array, edits: readonly XlsxEdit[]): Promise<Workbook> {
	const before = await loadXlsx(bytes);
	const moves = edits.filter(
		(edit) => shiftOf(edit) || ['addSheet', 'renameSheet', 'deleteSheet'].includes(edit.op),
	);
	if (!moves.length) return before;
	try {
		runXlsxEdits(before, moves, {}, { recalculate: false });
		return before;
	} catch {
		// A move that only works after another edit: compare by address, which lists too much.
		return loadXlsx(bytes);
	}
}

const same = (a: CellValue, b: CellValue) => JSON.stringify(a) === JSON.stringify(b);

/**
 * Proposes `edits` like `proposeXlsxEdits`, and says for each edit what it meets where it runs:
 * what the cells held, what is lost and where it all ends up, so a person can approve it from a
 * list. Nothing is saved. To accept only some of the edits, review those again.
 */
export async function reviewXlsxEdits(
	bytes: Uint8Array,
	edits: readonly XlsxEdit[],
	options: XlsxEditReviewOptions = {},
): Promise<XlsxEditReview> {
	const after = await loadXlsx(bytes);
	const steps: XlsxEditStep[] = [];
	const named: (NamedCells | undefined)[] = [];
	const watched: ReturnType<typeof watchedBy>[] = [];
	const maxLost = options.maxLost ?? 20;
	runXlsxEdits(after, edits, options, {
		step(edit, index, apply) {
			const own = watchedBy(edit, after);
			steps.push(takeStep(after, edit, apply, maxLost));
			for (let earlier = 0; earlier < index; earlier++) {
				named[earlier] = follow(named[earlier], edit, after);
				watched[earlier] = followWatched(watched[earlier], edit, after);
			}
			watched.push(own);
			named.push(namedBy(edit, after));
		},
	});
	await automationWorkbookOptions(after);
	const maxDifferences = options.maxDifferences ?? 1000;
	// The steps cover the cells typed into and emptied, so those leave the room for the others.
	const known = steps.reduce((sum, step) => sum + (step.cells?.length ?? 0) + step.lostCount, 0);
	const comparison = compareWorkbooks(await alignedOriginal(bytes, edits), after, {
		categories: ['enteredValue', 'formula', 'calculatedValue'],
		maxDifferences: maxDifferences + known,
		sheetMatch: 'sheetId',
	});
	const effects = comparison.sheets.flatMap((sheet) => {
		const own = named.filter((item) => item?.says && item.sheet === sheet.afterIndex);
		const said = ({ address, after: { value } }: CellDifference) =>
			own.some(
				(item) =>
					(item!.says === 'typed' || value === null) &&
					item!.ranges.some((range) => rangeContains(range, address)),
			);
		return sheet.cells
			.filter((cell) => !same(cell.before.value, cell.after.value) && !said(cell))
			.map((cell) => ({
				sheet: sheet.name,
				address: formatAddress(cell.address),
				before: cell.before.value,
				after: cell.after.value,
			}));
	});
	settleSteps(after, steps, watched, named, maxLost);
	steps.forEach((step, index) => {
		const item = named[index];
		if (item?.ranges.length)
			step.at = { sheet: item.sheet, ranges: item.ranges.map((range) => formatRange(range)) };
	});
	return {
		proposal: createEditProposal('xlsx', bytes, edits),
		steps,
		effects: effects.slice(0, maxDifferences),
		truncated: comparison.truncated || effects.length > maxDifferences,
		warnings: after.warnings,
	};
}
