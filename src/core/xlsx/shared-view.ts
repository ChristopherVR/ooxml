// What the entries that load apart (the grid, collaboration, the headless editor, the links pane) agree
// on about one workbook.
import { sharedWeakMap } from '../opc/shared-state';
import type { Workbook } from './model';

// A per-workbook lease covers the lifetime of each live binding.
const bindings = sharedWeakMap<Workbook, number>('xlsx.sharedViews.v1');
const missingSheets = sharedWeakMap<Workbook, number>('xlsx.missingSheets.v1');
const unreadRooms = sharedWeakMap<Workbook, number>('xlsx.unreadRooms.v1');

export const MISSING_SHEET =
	'The shared workbook has no visible sheet. Wait for the editor with the remaining sheet to reconnect before editing or saving.';

export const UNREAD_ROOM =
	'The shared workbook could not be read completely, so it cannot be edited here. Save a copy of what you have, then stop sharing to go on working.';

function hold(holds: WeakMap<Workbook, number>, book: Workbook, pending: boolean): void {
	const count = (holds.get(book) ?? 0) + (pending ? 1 : -1);
	if (count > 0) holds.set(book, count);
	else holds.delete(book);
}

export const setSheetRecoveryPending = (book: Workbook, pending: boolean): void =>
	hold(missingSheets, book, pending);

/** While a read of the room has failed, `book` can lack what the others have. */
export const setRoomUnread = (book: Workbook, pending: boolean): void =>
	hold(unreadRooms, book, pending);

export const isRoomUnread = (book: Workbook): boolean => unreadRooms.has(book);

/** What a file needs. One with less than the others have is still this person's own copy. */
export function requireVisibleSheet(book: Workbook): void {
	if (missingSheets.has(book)) throw new Error(MISSING_SHEET);
}

/** What an edit, or writing to the room, needs. */
export function requireSharedSheet(book: Workbook): void {
	requireVisibleSheet(book);
	if (isRoomUnread(book)) throw new Error(UNREAD_ROOM);
}

export function sharingWorkbook(book: Workbook): boolean {
	return !!bindings.get(book);
}

/** Notes that `book` has values of a room, which can be what no edit here makes. */
export function markShared(book: Workbook): void {
	bindings.set(book, bindings.get(book) ?? 0);
}

/** Whether `book` is or was shared. */
export const wasShared = (book: Workbook): boolean => bindings.has(book);

export function requireDefaultView(book: Workbook): void {
	if (book.sheets.some((sheet) => sheet.activeNamedView))
		throw new Error('Return to Default before applying shared workbook changes.');
}

export function bindSharedView(book: Workbook): () => void {
	requireDefaultView(book);
	bindings.set(book, (bindings.get(book) ?? 0) + 1);
	let released = false;
	return () => {
		if (released) return;
		released = true;
		bindings.set(book, bindings.get(book)! - 1);
	};
}

// The key under which a session exposes its edit context to entries built apart from the main
// one (for example `ooxml-core/xlsx/links`). A registered symbol, so every bundle agrees on it.
export const EDIT_CONTEXT = Symbol.for('ooxml-core.xlsx.editContext');

/**
 * The key of the session's `redrawPivots` (`pivot-redraw.ts`). A collaboration binding calls it, so
 * its own entry does not have to load the code that lays a report out.
 */
export const REDRAW_PIVOTS = Symbol.for('ooxml-core.xlsx.redrawPivots.v1');
