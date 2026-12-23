// Finds the PivotTables a transaction may have left with cells of two definitions, and proves which
// cells the drawing of a definition that lost wrote. Yjs keeps one value per key, but a value it
// dropped can still be read until the transaction is cleaned up, which is after the binding's
// `afterTransaction`; those an undo step may need again are kept longer.
//
// The proof: every write of a PivotTable records the clock range of its own transaction
// (`drawn`). A cell inside the report whose Yjs item is in such a range was drawn, because one
// transaction holds the outcome of one edit and a report's own cells cannot be edited. What the
// same person types later, or typed before, has other clocks.
import * as Y from 'yjs';
import { formatAddress, parseAddress, rangeContains } from '../address';
import { forEachCellInRange } from '../cells';
import type { FormerReport, MergedReport } from '../edit/pivot-redraw';
import type { ExternalChange } from '../edit/external';
import type { DrawnRange, PivotTable, Workbook } from '../model';
import { isPivotFill, pivotOutputMixed } from '../pivot/output-marks';
import { pivotSpec } from './pivot-spec';
import { type SharedWorkbook, changedKeys, childMap, isRecord } from './schema';
import { type SheetKeys, sheetEntries } from './sheets';

/** The part of an undo step that says what it had replaced. */
export type UndoneStep = Pick<Y.UndoManager['undoStack'][number], 'deletions' | 'insertions'>;

/** Definitions looked at per report and transaction; one for each person who lost. */
const MAX_FORMER = 8;
/** Older values of one cell looked at for what an undo brought back. */
const MAX_VALUES = 64;

/** `Y.isDeleted` needs the sorted set of a finished transaction; a running one is not sorted. */
const inSet = (set: UndoneStep['deletions'], { client, clock }: Y.ID): boolean =>
	!!set.clients.get(client)?.some((run) => clock >= run.clock && clock < run.clock + run.len);

const inRanges = (ranges: readonly DrawnRange[] | undefined, { client, clock }: Y.ID): boolean =>
	!!ranges?.some(([by, from, to]) => by === client && clock >= from && clock < to);

const idKey = ({ client, clock }: Y.ID): string => `${client}:${clock}`;

const same = (a: Y.ID | null, b: Y.ID): boolean => !!a && Y.compareIDs(a, b);

const rawOf = (item: Y.Item): unknown => item.content.getContent().at(-1);

interface LostValue {
	pivot: PivotTable;
	/** The definition the undone step had replaced. */
	replaced: boolean;
}

/** The definitions of `key` the transaction dropped, newest first. */
function lostValues(
	map: Y.Map<unknown>,
	key: string,
	transaction: Y.Transaction,
	step: UndoneStep | undefined,
): { items: LostValue[]; more: boolean } {
	const items: LostValue[] = [];
	const current = map._map.get(key);
	// Each person's own earlier values are behind the last one they wrote: `origin` leads there.
	const chains = new Set<string>();
	const expect = (origin: Y.ID | null | undefined): void => {
		if (origin) chains.add(idKey(origin));
	};
	expect(current?.origin);
	let read = 0;
	for (let item = current?.left ?? null; item; item = item.left) {
		const seen = chains.delete(idKey(item.lastId));
		expect(item.origin);
		if (!item.deleted) continue;
		const now = Y.isDeleted(transaction.deleteSet, item.id);
		const lost = !seen && now;
		const replaced = !!step && Y.isDeleted(step.deletions, item.id);
		const undone = !!step && (now || replaced);
		if (!lost && !undone) continue;
		const raw = rawOf(item);
		if (!isRecord(raw)) continue;
		// One that cannot be read counts too: checking it is most of the work.
		if (read++ === MAX_FORMER) return { items, more: true };
		const pivot = pivotSpec.decode(raw.d);
		if (pivot) items.push({ pivot, replaced });
	}
	return { items, more: false };
}

export interface MergeInput {
	shared: SharedWorkbook;
	keys: SheetKeys;
	workbook: Workbook;
	/** Undefined when the whole room was read. */
	transaction: Y.Transaction | undefined;
	step: UndoneStep | undefined;
	/** The reports of the changed keys before the change was applied. */
	before: ReadonlyMap<string, PivotTable | undefined>;
	change: ExternalChange | undefined;
}

/** The reports to compare with their layout. A report one person changes in peace is not one. */
export function mergedPivots(input: MergeInput): MergedReport[] {
	const { shared, keys, workbook, transaction, step, before, change } = input;
	const map = shared.parts.pivots;
	const out: MergedReport[] = [];
	const entries = sheetEntries(shared.sheets);
	workbook.sheets.forEach((sheet, index) => {
		if (!sheet.pivotTables?.length) return;
		const sheetKey = keys.find(sheet, entries);
		const holder = sheetKey === undefined ? undefined : childMap(shared.sheets, sheetKey);
		const cells = holder && childMap(holder, 'cells');
		if (sheetKey === undefined || !cells) return;
		const ids = keys.ids(sheetKey, 'pivots');
		const itemAt = (row: number, col: number): Y.Item | undefined =>
			cells._map.get(formatAddress({ row, col }));
		// Writes that lost change nothing on the sheet and still say that somebody else drew there.
		const touched = [
			...(change?.cells ?? []).filter((cell) => cell.sheet === index),
			...[...changedKeys(transaction, cells)].flatMap((key) => parseAddress(key ?? '') ?? []),
		];
		for (const pivot of sheet.pivotTables) {
			const id = ids.byItem.get(pivot);
			const key = `${sheetKey}/${id}`;
			const entry = id === undefined ? undefined : map._map.get(key);
			if (!entry || entry.deleted) continue;
			const { client } = entry.id;
			/**
			 * Whether the ranges say who drew the cells. A room only older releases wrote has none, so
			 * there the writer tells. One of those that edits a report copies the ranges it read and adds
			 * none for its own cells, which then count as foreign: only cells that also differ from the
			 * layout are affected, and only by a mark.
			 */
			const stamped = !!pivot.drawn?.by.length;
			const foreign = (row: number, col: number): boolean => {
				const item = itemAt(row, col);
				return (
					!!item &&
					!item.deleted &&
					(item.id.client !== client || stamped) &&
					!inRanges(pivot.drawn?.by, item.id)
				);
			};
			/** Whether the room has all the cells the author filled, and nobody else's between them. */
			const asDrawn = (filled: number | undefined): boolean => {
				let count = 0;
				let others = false;
				forEachCellInRange(sheet, pivot.location, (cell, row, col) => {
					// What was only drawn here is missing in the room.
					if (cell.value === null || isPivotFill(sheet, formatAddress({ row, col }), cell)) return;
					count++;
					others ||= foreign(row, col);
				});
				return !others && count === filled;
			};
			const { items, more } = transaction
				? lostValues(map, key, transaction, step)
				: { items: [], more: false };
			const old = before.get(key);
			const changed = before.has(key);
			/** It needed a refresh before this change, and may still. */
			const wasMixed = pivotOutputMixed(old ?? pivot);
			const suspicious =
				items.length > 0 ||
				more ||
				(changed && (!old || wasMixed || (stamped && !asDrawn(pivot.drawn?.cells)))) ||
				touched.some(
					({ row, col }) =>
						rangeContains(pivot.location, { row, col }) &&
						(!changed ||
							// Where the author says how many cells are filled, `asDrawn` compares that.
							(!stamped && !cells.has(formatAddress({ row, col }))) ||
							foreign(row, col)),
				);
			if (!suspicious) continue;
			/** The value an undo copied back into the cell. */
			const revived = (item: Y.Item): Y.Item | undefined => {
				if (!step) return undefined;
				let from = item.left;
				for (let n = 0; from && n < MAX_VALUES; n++, from = from.left)
					if (same(from.redone, item.id)) return from;
				return undefined;
			};
			const formers = items.map(({ pivot: former, replaced }): FormerReport => {
				const live = (row: number, col: number): Y.Item | undefined => {
					const item = rangeContains(former.location, { row, col }) ? itemAt(row, col) : undefined;
					return item?.deleted ? undefined : item;
				};
				return {
					pivot: former,
					drew(row, col) {
						const item = live(row, col);
						if (!item) return false;
						if (inRanges(former.drawn?.by, item.id)) return true;
						const from = replaced ? revived(item) : undefined;
						return !!from && inRanges(former.drawn?.by, from.id);
					},
				};
			});
			const conflict = items.length > 0 || more || wasMixed;
			out.push({ pivot, formers, conflict, more, foreign });
		}
	});
	return out;
}

/**
 * Puts back the entries an undo removed instead of restoring. When a collaborator wrote the same entry
 * at the same moment and lost, Yjs sees a conflict and undoes the step to nothing at all. An edit can
 * write many entries that are not its own: a new rule gives every other rule of the sheet a number.
 */
export function restoreUndone(transaction: Y.Transaction, step: UndoneStep): void {
	for (const [type, keys] of [...transaction.changed]) {
		if (!(type instanceof Y.Map)) continue;
		const map = type as Y.Map<unknown>;
		for (const key of [...keys]) {
			const last = key === null || map.has(key) ? undefined : map._map.get(key);
			if (!last || !inSet(transaction.deleteSet, last.id)) continue;
			const replaced = ({ id }: Y.Item): boolean =>
				Y.isDeleted(step.deletions, id) && !Y.isDeleted(step.insertions, id);
			let former = last.left;
			while (former && !replaced(former)) former = former.left;
			const raw = former && rawOf(former);
			// A nested map is not a value that can be written again.
			if (former?.content instanceof Y.ContentAny) map.set(key!, raw);
		}
	}
}
