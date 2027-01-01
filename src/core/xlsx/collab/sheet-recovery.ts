import * as Y from 'yjs';
import type { Workbook } from '../model';
import { sheetNameProblem } from '../workbook';
import type { UndoneStep } from './pivot-merges';
import { changedKeys, childMap, isRecord, LAST_VISIBLE, type SharedWorkbook } from './schema';
import type { SheetKeys } from './sheets';

function capture(deletions: UndoneStep['deletions'], item: Y.Item): void {
	const ranges = deletions.clients.get(item.id.client) ?? [];
	ranges.push({ clock: item.id.clock, len: item.length });
	deletions.clients.set(item.id.client, ranges);
}

/** Only the writer with the elected sheet can still have its latest edits. */
export function electedSheet(shared: SharedWorkbook, keys: SheetKeys, workbook: Workbook) {
	const elected = shared.meta.get(LAST_VISIBLE);
	if (elected !== undefined && (!isRecord(elected) || elected.writer !== shared.meta.doc?.clientID))
		return;
	let index = workbook.sheets.findIndex(
		(sheet) =>
			sheet.state === 'visible' && (!isRecord(elected) || keys.find(sheet, []) === elected.sheet),
	);
	// With three or more writers an earlier delivery can already have removed the
	// nominated sheet. Only its writer may recover the last tab it still sees.
	if (index < 0 && isRecord(elected) && typeof elected.sheet === 'string')
		index = workbook.sheets.findIndex((sheet) => sheet.state === 'visible');
	const sheet = workbook.sheets[index];
	const key = sheet && keys.find(sheet, []);
	if (sheet && key) return { index, sheet, key };
}

/**
 * Capture only the deleted sheet subtree, before Yjs collects it. Restoring the original
 * entries through Yjs preserves the links used by Undo and Redo for earlier cell edits.
 * Keep the capture while the write gate is closed. No other part of the remote transaction
 * (in particular another sheet's cells) may be replayed.
 */
export function holdDeletedSheet(shared: SharedWorkbook, key: string, transaction: Y.Transaction) {
	const root = shared.sheets._map.get(key);
	if (
		!root?.deleted ||
		!(root.content instanceof Y.ContentType) ||
		!Y.isDeleted(transaction.deleteSet, root.id)
	)
		return;
	const map = root.content.type;
	const deleteSet = Y.createDeleteSet();
	Y.iterateDeletedStructs(transaction, transaction.deleteSet, (item) => {
		if (!(item instanceof Y.Item) || (item !== root && !Y.isParentOf(map, item))) return;
		capture(deleteSet, item);
	});
	const history = new Y.UndoManager(shared.sheets, {
		trackedOrigins: new Set([transaction.origin]),
	});
	// The inverse has no insertions to undo. The capture keeps just these deletions alive.
	history.afterTransactionHandler({
		...transaction,
		deleteSet,
		afterState: transaction.beforeState,
	});
	history.removeTrackedOrigin(transaction.origin);
	return { key, history };
}

/**
 * A concurrent rename can stop Yjs restoring the name of a deleted sheet, even though the
 * sheet and its cells came back. Only recover the name deleted by this step, and only in
 * the copy of that exact props map. Normal sheet reads still reject incomplete entries
 * and resolve name collisions in key order.
 */
export function restoreDeletedSheetNames(
	sheets: Y.Map<unknown>,
	transaction: Y.Transaction,
	step: UndoneStep,
): void {
	const missing = new Set<Y.Map<unknown>>();
	for (const key of changedKeys(transaction, sheets)) {
		const sheet = key === null ? undefined : childMap(sheets, key);
		const props = sheet && childMap(sheet, 'props');
		if (props && !props.has('name')) missing.add(props);
	}
	if (!missing.size) return;

	const names = Y.createDeleteSet();
	Y.iterateDeletedStructs(transaction, step.deletions, (item) => {
		if (
			!(item instanceof Y.Item) ||
			item.parentSub !== 'name' ||
			item.redone ||
			!(item.content instanceof Y.ContentAny) ||
			!(item.parent instanceof Y.Map) ||
			Y.isDeleted(step.insertions, item.id)
		)
			return;
		const original = item.parent._item;
		if (!original?.redone || !Y.isDeleted(step.deletions, original.id)) return;
		const content = Y.getItem(transaction.doc.store, original.redone).content;
		if (!(content instanceof Y.ContentType) || !(content.type instanceof Y.Map)) return;
		const props = content.type as Y.Map<unknown>;
		const name: unknown = item.content.getContent().at(-1);
		if (!missing.delete(props) || typeof name !== 'string' || sheetNameProblem(name)) return;
		capture(names, item);
	});
	if (!names.clients.size) return;
	// Retry only those missing names. Let Yjs link the restored values to their originals
	// so an earlier local rename can still be undone and redone.
	const retry = new Y.UndoManager(sheets, { ignoreRemoteMapChanges: true });
	try {
		retry.undoStack.push({ deletions: names, insertions: Y.createDeleteSet(), meta: new Map() });
		retry.undo();
	} finally {
		retry.destroy();
	}
}
