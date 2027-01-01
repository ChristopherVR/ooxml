import * as Y from 'yjs';
import { renameSheetInFormula } from '../edit/deps';
import type { Workbook } from '../model';
import { sheetNameProblem } from '../workbook';
import type { UndoneStep } from './pivot-merges';
import { changedKeys, childMap, isRecord, LAST_VISIBLE, type SharedWorkbook } from './schema';
import { sheetEntries, type SheetKeys } from './sheets';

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
	shared: SharedWorkbook,
	transaction: Y.Transaction,
	step: UndoneStep,
): void {
	const { sheets } = shared;
	const missing = new Map<Y.Map<unknown>, string>();
	const restored = new Map<string, string>();
	for (const key of changedKeys(transaction, sheets)) {
		const sheet = key === null ? undefined : childMap(sheets, key);
		const props = sheet && childMap(sheet, 'props');
		if (props && key !== null && !props.has('name')) missing.set(props, key);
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
		const key = missing.get(props);
		if (!key || typeof name !== 'string' || sheetNameProblem(name)) return;
		missing.delete(props);
		restored.set(key, name);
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
	for (const entry of sheetEntries(sheets)) {
		const old = restored.get(entry.key);
		if (old) restoreReferences(shared, transaction, step, entry.key, old, entry.name);
	}
}

/** Only consider cells and names actually rewritten by the deletion. If the
 * concurrent rename won, the formula must still be exactly its automatic rewrite.
 * The tab's display name can now have a suffix because its old name was reused. */
function restoreReferences(
	{ sheets, names, meta }: SharedWorkbook,
	transaction: Y.Transaction,
	step: UndoneStep,
	key: string,
	old: string,
	name: string,
) {
	const marker = meta._map.get('rename:' + key);
	const note = meta.get('rename:' + key);
	const renamed =
		marker &&
		isRecord(note) &&
		typeof note.name === 'string' &&
		!sheetNameProblem(note.name) &&
		typeof note.first === 'number' &&
		Number.isSafeInteger(note.first) &&
		note.first >= 0
			? { ...marker.id, first: note.first, name: note.name }
			: undefined;
	if (!renamed && old === name) return;
	const maps = new Set([names]);
	for (const sheet of sheets.values()) {
		const cells = sheet instanceof Y.Map && childMap(sheet, 'cells');
		if (cells) maps.add(cells);
	}
	Y.iterateDeletedStructs(transaction, step.deletions, (item) => {
		if (
			!(item instanceof Y.Item) ||
			!(item.parent instanceof Y.Map) ||
			!maps.has(item.parent) ||
			!item.parentSub ||
			!(item.content instanceof Y.ContentAny) ||
			Y.isDeleted(step.insertions, item.id)
		)
			return;
		const before: unknown = item.content.getContent().at(-1);
		const map = item.parent;
		const current = map.get(item.parentSub);
		const id = map._map.get(item.parentSub)?.id;
		if (
			!id ||
			!isRecord(before) ||
			typeof before.f !== 'string' ||
			before.f.length > 32767 ||
			!isRecord(current) ||
			typeof current.f !== 'string'
		)
			return;
		const restored =
			id.client === transaction.doc.clientID &&
			id.clock >= (transaction.beforeState.get(id.client) ?? 0);
		if (!restored) {
			if (
				!renamed ||
				id.client !== renamed.client ||
				id.clock < renamed.first ||
				id.clock >= renamed.clock ||
				before.f === current.f ||
				renameSheetInFormula(before.f, old, renamed.name) !== current.f
			)
				return;
		}
		const formula = old === name ? before.f : renameSheetInFormula(before.f, old, name);
		if (formula !== current.f) map.set(item.parentSub, { ...current, f: formula });
	});
}
