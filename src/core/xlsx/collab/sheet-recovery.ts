import * as Y from 'yjs';
import type { Workbook } from '../model';
import { isRecord, LAST_VISIBLE, type SharedWorkbook } from './schema';
import type { SheetKeys } from './sheets';

/** Only the writer with the elected sheet can still have its latest edits. */
export function electedSheet(shared: SharedWorkbook, keys: SheetKeys, workbook: Workbook) {
	const elected = shared.meta.get(LAST_VISIBLE);
	if (elected !== undefined && (!isRecord(elected) || elected.writer !== shared.meta.doc?.clientID))
		return;
	const index = workbook.sheets.findIndex(
		(sheet) =>
			sheet.state === 'visible' && (!isRecord(elected) || keys.find(sheet, []) === elected.sheet),
	);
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
		const ranges = deleteSet.clients.get(item.id.client) ?? [];
		ranges.push({ clock: item.id.clock, len: item.length });
		deleteSet.clients.set(item.id.client, ranges);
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
