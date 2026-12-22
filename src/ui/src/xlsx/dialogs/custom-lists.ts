// The user's own sort custom lists (Excel's Options > Edit Custom Lists, application wide).
// A host can keep them (`customization.customLists`). Otherwise they are in the browser's
// localStorage when it is available and last for the session when it is not.
import { getCell, isCellError, type CellRange, type Worksheet } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { customizationOf } from '../customization';

const KEY = 'ooxml.xlsx.customLists';

/**
 * Every stored entry in its place. The ones this editor cannot use (too long, malformed, past the
 * cap) are never shown, and are handed back as they were when the rest is saved.
 */
type Stored = readonly unknown[];
let memory: Stored = [];
/**
 * What the user made of a host's lists, per editor. It holds until the host passes other lists than
 * the ones the edit started from, whether or not it recreates the provider object.
 */
const hosted = new WeakMap<EditorContext, { base: string; stored: Stored }>();

/** Bounds of this editor on stored and host-supplied lists. A saved sort joins the items in one
 * text, and this is the longest one a shared sheet view takes. */
export const MAX_CUSTOM_LISTS = 255;
export const MAX_CUSTOM_LIST_TEXT = 8192;

const fits = (items: readonly string[]): boolean => {
	let length = items.length - 1;
	for (const item of items) if ((length += item.length) > MAX_CUSTOM_LIST_TEXT) return false;
	return length <= MAX_CUSTOM_LIST_TEXT;
};

const isUsable = (list: unknown): list is string[] =>
	Array.isArray(list) &&
	list.length > 0 &&
	list.length <= MAX_CUSTOM_LIST_TEXT &&
	list.every((s) => typeof s === 'string') &&
	fits(list);

/** The lists the user sees, each with its place among the stored entries. */
function usable(stored: Stored): { items: string[]; at: number }[] {
	const out: { items: string[]; at: number }[] = [];
	for (let at = 0; at < stored.length && out.length < MAX_CUSTOM_LISTS; at++) {
		const list = stored[at];
		if (isUsable(list)) out.push({ items: [...list], at });
	}
	return out;
}

const entriesOf = (lists: unknown): Stored => (Array.isArray(lists) ? lists : []);

function write(ctx: EditorContext | undefined, stored: Stored): void {
	const provider = ctx && customizationOf(ctx).customLists;
	if (provider) {
		hosted.set(ctx, { base: JSON.stringify(entriesOf(provider.lists)), stored });
		const failed = () =>
			ctx.toast(
				ctx.t('Your custom lists could not be saved. They last for this session.'),
				'warning',
			);
		try {
			const all = stored.map((list) => (Array.isArray(list) ? [...list] : list)) as string[][];
			Promise.resolve(provider.save?.(all)).catch(failed);
		} catch {
			failed();
		}
		return;
	}
	memory = stored;
	try {
		globalThis.localStorage?.setItem(KEY, JSON.stringify(stored));
	} catch {
		// Storage can be blocked; the list then lasts for the session.
	}
}

function read(ctx: EditorContext | undefined): Stored {
	const provider = ctx && customizationOf(ctx).customLists;
	if (provider) {
		const stored = entriesOf(provider.lists);
		const edit = hosted.get(ctx);
		if (!edit) return stored;
		if (edit.base === JSON.stringify(stored)) return edit.stored;
		hosted.delete(ctx);
		return stored;
	}
	try {
		const raw = globalThis.localStorage?.getItem(KEY);
		if (raw === null || raw === undefined) return memory;
		const parsed: unknown = JSON.parse(raw);
		return Array.isArray(parsed) ? parsed : memory;
	} catch {
		return memory;
	}
}

const cleanItems = (items: readonly string[]): string[] =>
	items.map((item) => item.trim()).filter((item) => item.length > 0);

/** The saved user lists, oldest first. */
export const userSortLists = (ctx?: EditorContext): string[][] =>
	usable(read(ctx)).map(({ items }) => items);

/** Saves a list unless an equal one exists; returns its index, or -1 when it cannot be kept. */
export function saveUserSortList(items: readonly string[], ctx?: EditorContext): number {
	const cleaned = cleanItems(items);
	if (cleaned.length === 0 || !fits(cleaned)) return -1;
	const stored = read(ctx);
	const lists = usable(stored);
	const same = lists.findIndex(
		({ items: list }) =>
			list.length === cleaned.length && list.every((item, i) => item === cleaned[i]),
	);
	if (same >= 0) return same;
	if (lists.length >= MAX_CUSTOM_LISTS) return -1;
	write(ctx, [...stored, cleaned]);
	return lists.length;
}

/** Replaces the user list at `index` with `items` (rename/edit); returns false if invalid. */
export function updateUserSortList(
	index: number,
	items: readonly string[],
	ctx?: EditorContext,
): boolean {
	const cleaned = cleanItems(items);
	const stored = read(ctx);
	const target = usable(stored)[index];
	if (!target || cleaned.length === 0 || !fits(cleaned)) return false;
	write(
		ctx,
		stored.map((list, at) => (at === target.at ? cleaned : list)),
	);
	return true;
}

/** Deletes the user list at `index`; returns false if out of range. */
export function deleteUserSortList(index: number, ctx?: EditorContext): boolean {
	const stored = read(ctx);
	const target = usable(stored)[index];
	if (!target) return false;
	write(
		ctx,
		stored.filter((_, at) => at !== target.at),
	);
	return true;
}

/** Extracts non-empty cell values from `range` in row-major order for Custom Lists import. */
export function importSortListFromRange(sheet: Worksheet, range: CellRange): string[] {
	const r0 = Math.min(range.start.row, range.end.row);
	const r1 = Math.max(range.start.row, range.end.row);
	const c0 = Math.min(range.start.col, range.end.col);
	const c1 = Math.max(range.start.col, range.end.col);
	const out: string[] = [];
	// Only rows and cells that exist: a whole-sheet range must not visit every address.
	const rows = [...sheet.rows.keys()].filter((r) => r >= r0 && r <= r1).sort((a, b) => a - b);
	for (const r of rows) {
		const cols = [...sheet.rows.get(r)!.keys()].filter((c) => c >= c0 && c <= c1);
		for (const c of cols.sort((a, b) => a - b)) {
			const cell = getCell(sheet, r, c);
			if (!cell || cell.value === null || isCellError(cell.value)) continue;
			const text = String(cell.value).trim();
			if (text.length > 0) out.push(text);
			// One item more than a list can hold, so saving it says that it is too long.
			if (out.length > MAX_CUSTOM_LIST_TEXT) return out;
		}
	}
	return out;
}

/** Forgets every user list (tests, and a reset). */
export function clearUserSortLists(): void {
	memory = [];
	try {
		globalThis.localStorage?.removeItem(KEY);
	} catch {
		// Nothing to remove.
	}
}
