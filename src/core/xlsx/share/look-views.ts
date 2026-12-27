// A custom view of a shared workbook (View > Custom Views): its name, what it includes, and for each
// sheet, by its key, what the view recorded. A view is one entry, so of one that two people replace
// at once the last wins. The hidden names with its rows, columns and ranges travel with the names.
// Page breaks and extensions of a view, and the place of its window, stay with their peer.
import type { SheetView, Workbook, Worksheet } from '../model';
import type { CustomSheetView } from '../model-custom-views';
import { VIEW_KEYS } from '../view-zoom';
import { createWorksheet } from '../workbook';
import { hasOnly, isOneOf, isRecord, isWhole } from './checks';
import type { LookItem } from './look';
import { isXmlText } from './shape-grammar';

/** Writes the settings of a sheet into a map, and reads them (`collab/settings.ts`). */
export interface SettingCodec {
	encode: (sheet: Worksheet) => Record<string, unknown>;
	decode: (raw: Record<string, unknown>, sheet: Worksheet) => boolean;
}

const GUID = /^\{[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}\}$/i;
export const VIEW = 'view/';
/** What was last here of each view, by sheet: a view that comes back has again what stays here. */
const seen = new WeakMap<
	Worksheet | Workbook,
	Map<string, { attrs: Record<string, string>; extra?: string[] }>
>();
const seenOf = (owner: Worksheet | Workbook) => {
	let views = seen.get(owner);
	if (!views) seen.set(owner, (views = new Map()));
	return views;
};
/** Attributes of a sheet's part of a view that nothing here reads, by their values. */
const ATTRIBUTES = /^(?:showPageBreaks|printArea|filterUnique|showRuler|state|colorId)$/;
const VALUES = /^(?:0|1|true|false|\d{1,3}|visible|hidden|veryHidden)$/;

const isCell = (raw: unknown): boolean =>
	isRecord(raw) &&
	hasOnly(raw, { row: (v) => isWhole(v, 0, 1_048_575), col: (v) => isWhole(v, 0, 16_383) });
const isArea = (raw: unknown): boolean =>
	isRecord(raw) && hasOnly(raw, { start: isCell, end: isCell }) && !!raw.start && !!raw.end;
const isSelection = (raw: unknown): boolean =>
	isRecord(raw) &&
	isCell(raw.active) &&
	Array.isArray(raw.ranges) &&
	raw.ranges.length <= 256 &&
	raw.ranges.every(isArea);

const isZoom = (v: unknown): boolean => isWhole(v, 10, 400);
/** What of a view the settings of a sheet leave to each person. */
const OWN: Record<string, (value: unknown) => boolean> = {
	zoom: isZoom,
	otherZooms: (raw) =>
		isRecord(raw) && hasOnly(raw, Object.fromEntries(VIEW_KEYS.map((key) => [key, isZoom]))),
	mode: isOneOf('normal', 'pageBreakPreview', 'pageLayout'),
	topLeft: isCell,
	selection: isSelection,
};

function encodePart(view: CustomSheetView, settings: SettingCodec): Record<string, unknown> {
	const sheet = createWorksheet('', 1);
	sheet.view = view.view;
	if (view.filter) sheet.autoFilter = view.filter;
	if (view.pageSetup) sheet.pageSetup = view.pageSetup;
	if (view.printOptions) sheet.printOptions = view.printOptions;
	const own = Object.entries(OWN).flatMap(([name, check]) => {
		const value = view.view[name as keyof SheetView];
		return value !== undefined && check(value) ? [[name, value]] : [];
	});
	const attrs = Object.entries(view.attrs)
		.filter(([name, value]) => ATTRIBUTES.test(name) && VALUES.test(value))
		.sort(([a], [b]) => (a < b ? -1 : 1));
	return {
		s: settings.encode(sheet),
		v: Object.fromEntries(own),
		...(view.hiddenRows && { r: true }),
		...(view.hiddenColumns && { c: true }),
		...(view.showAutoFilter && { f: true }),
		...(attrs.length && { a: Object.fromEntries(attrs) }),
	};
}

const isTrue = (v: unknown): boolean => v === true;
const PART = {
	s: isRecord,
	v: (raw: unknown) => isRecord(raw) && hasOnly(raw, OWN),
	r: isTrue,
	c: isTrue,
	f: isTrue,
	a: (raw: unknown) =>
		isRecord(raw) &&
		Object.entries(raw).every(
			([name, value]) => ATTRIBUTES.test(name) && typeof value === 'string' && VALUES.test(value),
		),
};

function decodePart(
	guid: string,
	raw: unknown,
	settings: SettingCodec,
	local: { attrs: Record<string, string>; extra?: string[] } | undefined,
): CustomSheetView | undefined {
	if (!isRecord(raw) || !hasOnly(raw, PART) || !isRecord(raw.s)) return undefined;
	const sheet = createWorksheet('', 1);
	if (!settings.decode(raw.s, sheet)) return undefined;
	return {
		guid,
		view: { ...sheet.view, ...structuredClone(raw.v as Partial<SheetView> | undefined) },
		...(raw.r === true && { hiddenRows: true }),
		...(raw.c === true && { hiddenColumns: true }),
		...(sheet.autoFilter && { filter: sheet.autoFilter }),
		...(raw.f === true && { showAutoFilter: true }),
		...(sheet.pageSetup && { pageSetup: sheet.pageSetup }),
		...(sheet.printOptions && { printOptions: sheet.printOptions }),
		attrs: { ...local?.attrs, ...(raw.a as Record<string, string> | undefined) },
		extra: local?.extra ?? [],
	};
}

const viewItem = (
	workbook: Workbook,
	guid: string,
	sheetKeys: readonly (string | undefined)[],
	settings: SettingCodec,
): LookItem => ({
	optional: true,
	fixed: true,
	field: 'view',
	read: () => {
		const view = workbook.customViews?.find((entry) => entry.guid === guid);
		if (!view || !isXmlText(view.name, 255)) return undefined;
		seenOf(workbook).set(guid, view);
		const active = workbook.sheets.findIndex(
			({ sheetId }) => String(sheetId) === view.attrs.activeSheetId,
		);
		const parts = workbook.sheets.flatMap((sheet, index) => {
			const part = sheet.customViews?.find((entry) => entry.guid === guid);
			const key = sheetKeys[index];
			if (part) seenOf(sheet).set(guid, part);
			return part && key !== undefined ? [[key, encodePart(part, settings)] as const] : [];
		});
		return {
			n: view.name,
			...(!view.includePrintSettings && { p: false }),
			...(!view.includeHiddenRowCol && { h: false }),
			...(sheetKeys[active] !== undefined && { a: sheetKeys[active] }),
			s: Object.fromEntries(parts.sort(([a], [b]) => (a < b ? -1 : 1))),
		};
	},
	put: (raw) => {
		const others = (workbook.customViews ?? []).filter((entry) => entry.guid !== guid);
		const parts = new Map<Worksheet, CustomSheetView>();
		if (raw === undefined) {
			// Empty, not absent: without a list the views as read would be saved again.
			workbook.customViews = others;
		} else {
			if (!isRecord(raw) || !isXmlText(raw.n, 255) || !isRecord(raw.s)) return false;
			const sheets = raw.s;
			for (const [index, sheet] of workbook.sheets.entries()) {
				const key = sheetKeys[index];
				if (key === undefined || !Object.hasOwn(sheets, key)) continue;
				const part = decodePart(guid, sheets[key], settings, seenOf(sheet).get(guid));
				if (!part) return false;
				parts.set(sheet, part);
			}
			const attrs = { ...seenOf(workbook).get(guid)?.attrs };
			const active = workbook.sheets[sheetKeys.indexOf(raw.a as string)];
			if (active) attrs.activeSheetId = String(active.sheetId);
			else delete attrs.activeSheetId;
			const next = {
				guid,
				name: raw.n,
				includePrintSettings: raw.p !== false,
				includeHiddenRowCol: raw.h !== false,
				attrs,
			};
			// In the order of their ids, which is the same for everybody.
			workbook.customViews = [...others, next].sort((a, b) => (a.guid < b.guid ? -1 : 1));
		}
		for (const sheet of workbook.sheets) {
			const rest = (sheet.customViews ?? []).filter((entry) => entry.guid !== guid);
			const part = parts.get(sheet);
			if (part) rest.push(part);
			if (rest.length) sheet.customViews = rest;
			else delete sheet.customViews;
		}
		return true;
	},
});

/** A sheet that came back may still have its part of a view that was deleted since. */
export function dropLostViews({ customViews, sheets }: Workbook): void {
	if (!customViews) return;
	const guids = new Set(customViews.map(({ guid }) => guid));
	for (const sheet of sheets) {
		const rest = sheet.customViews?.filter(({ guid }) => guids.has(guid));
		if (rest?.length) sheet.customViews = rest;
		else delete sheet.customViews;
	}
}

/** The views of the workbook and of the room. */
export function* viewItems(
	workbook: Workbook,
	keys: Iterable<string>,
	sheetKeys: readonly (string | undefined)[],
	settings: SettingCodec,
): Generator<[key: string, item: LookItem]> {
	const guids = new Set((workbook.customViews ?? []).map(({ guid }) => guid));
	for (const key of keys) if (key.startsWith(VIEW)) guids.add(key.slice(VIEW.length));
	let count = 0;
	for (const guid of guids)
		if (GUID.test(guid) && ++count <= 1024)
			yield [`${VIEW}${guid}`, viewItem(workbook, guid, sheetKeys, settings)];
}
