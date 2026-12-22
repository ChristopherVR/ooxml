// The user's own sort custom lists (Excel's Options > Edit Custom Lists, application wide).
// A host can keep them (`customization.customLists`). Otherwise they are in the browser's
// localStorage when it is available and last for the session when it is not.
import { getCell, isCellError, type CellRange, type Worksheet } from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { customizationOf } from '../customization';

const KEY = 'ooxml.xlsx.customLists';
let memory: string[][] = [];
/**
 * What the user made of a host's lists, per editor. It holds until the host passes other lists than
 * the ones the edit started from, whether or not it recreates the provider object.
 */
const hosted = new WeakMap<EditorContext, { base: string; lists: string[][] }>();

/** Bounds of this editor on stored and host-supplied lists. A saved sort joins the items in one
 * text, and this is the longest one a shared sheet view takes. */
export const MAX_CUSTOM_LISTS = 255;
export const MAX_CUSTOM_LIST_TEXT = 8192;

const fits = (items: readonly string[]): boolean => {
	let length = items.length - 1;
	for (const item of items) if ((length += item.length) > MAX_CUSTOM_LIST_TEXT) return false;
	return length <= MAX_CUSTOM_LIST_TEXT;
};

const copies = (lists: readonly (readonly string[])[]): string[][] =>
	lists.map((list) => [...list]);

function write(ctx: EditorContext | undefined, lists: string[][]): void {
	const provider = ctx && customizationOf(ctx).customLists;
	if (provider) {
		hosted.set(ctx, { base: JSON.stringify(hostLists(provider.lists)), lists: copies(lists) });
		const failed = () =>
			ctx.toast(
				ctx.t('Your custom lists could not be saved. They last for this session.'),
				'warning',
			);
		try {
			Promise.resolve(provider.save?.(copies(lists))).catch(failed);
		} catch {
			failed();
		}
		return;
	}
	memory = lists.map((list) => [...list]);
	try {
		globalThis.localStorage?.setItem(KEY, JSON.stringify(memory));
	} catch {
		// Storage can be blocked; the list then lasts for the session.
	}
}

/** The usable lists; one that is malformed or too long is left out, and so are lists past the cap. */
function valid(lists: readonly unknown[]): string[][] {
	const out: string[][] = [];
	for (const list of lists.slice(0, MAX_CUSTOM_LISTS))
		if (
			Array.isArray(list) &&
			list.length > 0 &&
			list.length <= MAX_CUSTOM_LIST_TEXT &&
			list.every((s) => typeof s === 'string') &&
			fits(list)
		)
			out.push(list);
	return out;
}

const hostLists = (lists: unknown): string[][] => (Array.isArray(lists) ? valid(lists) : []);

function read(ctx: EditorContext | undefined): string[][] {
	const provider = ctx && customizationOf(ctx).customLists;
	if (provider) {
		const lists = hostLists(provider.lists);
		const edit = hosted.get(ctx);
		if (edit?.base === JSON.stringify(lists)) return edit.lists;
		hosted.delete(ctx);
		return lists;
	}
	try {
		const raw = globalThis.localStorage?.getItem(KEY);
		if (raw === null || raw === undefined) return memory;
		const parsed: unknown = JSON.parse(raw);
		if (!Array.isArray(parsed)) return memory;
		return valid(parsed);
	} catch {
		return memory;
	}
}

const cleanItems = (items: readonly string[]): string[] =>
	items.map((item) => item.trim()).filter((item) => item.length > 0);

/** The saved user lists, oldest first. */
export const userSortLists = (ctx?: EditorContext): string[][] => copies(read(ctx));

/** Saves a list unless an equal one exists; returns its index, or -1 when it cannot be kept. */
export function saveUserSortList(items: readonly string[], ctx?: EditorContext): number {
	const cleaned = cleanItems(items);
	if (cleaned.length === 0 || !fits(cleaned)) return -1;
	const lists = read(ctx);
	const same = lists.findIndex(
		(list) => list.length === cleaned.length && list.every((item, i) => item === cleaned[i]),
	);
	if (same >= 0) return same;
	if (lists.length >= MAX_CUSTOM_LISTS) return -1;
	write(ctx, [...lists, cleaned]);
	return lists.length;
}

/** Replaces the user list at `index` with `items` (rename/edit); returns false if invalid. */
export function updateUserSortList(
	index: number,
	items: readonly string[],
	ctx?: EditorContext,
): boolean {
	const cleaned = cleanItems(items);
	const lists = read(ctx);
	if (index < 0 || index >= lists.length || cleaned.length === 0 || !fits(cleaned)) return false;
	const next = lists.map((list, i) => (i === index ? cleaned : [...list]));
	write(ctx, next);
	return true;
}

/** Deletes the user list at `index`; returns false if out of range. */
export function deleteUserSortList(index: number, ctx?: EditorContext): boolean {
	const lists = read(ctx);
	if (index < 0 || index >= lists.length) return false;
	write(
		ctx,
		lists.filter((_, i) => i !== index),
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
