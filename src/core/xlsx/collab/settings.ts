// Sheet settings in a shared workbook: plain JSON entries of the sheet's `props` map, last writer
// wins per setting (a filter edit and a concurrent page setup edit both survive):
//   af     AutoFilter (range, column criteria, its sort), without the `filterColumn` XML as read
//   sort   the sheet's saved sort (outside a filter or table)
//   freeze, split, grid, heads, zeros, rtl, fx
//          the sheet view a collaborator sees too, one entry each: frozen panes, split sizes,
//          gridlines, headings, zeros, right-to-left and formulas; zoom, view mode, scroll position
//          and selection stay with each user, as their own window. Frozen panes and a split set
//          at once resolve to the frozen panes on every peer
//   freezeStart
//          the first frozen cell where that is not A1, with the frozen counts it belongs to. It is
//          not part of `freeze`: a build that does not know it writes `freeze` back without it
//   page   page setup (orientation, paper, scaling, margins, print area, headers and footers)
//   print  print options (gridlines, headings, centring)
//   prot   sheet protection (flags, allowed actions, password hashes)
//   kept   the priorities now of the conditional rules that stay in a peer's package as read, by
//          rule id: an edit of the shared rules numbers these with them. The icon rules of
//          `xlsx:rules` are among them, since an earlier release keeps those as read too
// They are read only from a room stamped `meta.settings = 1` (see write.ts), so a room written by
// an older build leaves each peer's own settings alone. Entries are validated on read.
import { isRuleId } from '../conditional-icons';
import { freezeFrom } from '../freeze';
import type * as Y from 'yjs';
import { isAmount } from './style-checks';
import type { AutoFilter, SheetProtection, SheetView, Worksheet } from '../model';
import { createWorksheet } from '../workbook';
import { attempt } from '../share/checks';
import { isColumns, isSort } from './filter-checks';
import { isRecord, jsonEqual, setIfChanged } from './schema';
import {
	checkEach,
	type Checks,
	clone,
	isArea,
	isBool,
	isInt,
	isNum,
	isText,
	oneOf,
	optional,
	pass,
	type Setting,
	small,
} from './setting-checks';

/** A copy of the sheet's view with `name` set (absent when undefined); views are replaced. */
function setView<K extends keyof SheetView>(sheet: Worksheet, name: K, value: unknown): void {
	const view = { ...sheet.view };
	if (value === undefined) delete view[name];
	else view[name] = value as SheetView[K];
	sheet.view = view;
}

/** A view flag; `optional` ones (formulas) are absent when off. */
const flag = (
	key: string,
	name: 'showGridLines' | 'showHeaders' | 'showZeros' | 'rightToLeft' | 'showFormulas',
): Setting => ({
	key,
	read: (sheet) => (name === 'showFormulas' ? sheet.view[name] || undefined : sheet.view[name]),
	decode: (raw) => (isBool(raw) ? raw : undefined),
	// A sheet view written before the flag was shared keeps the local value.
	put: (sheet, value) => {
		if (name === 'showFormulas') setView(sheet, name, value === true || undefined);
		else if (value !== undefined) setView(sheet, name, value);
	},
});

interface FreezeStart {
	row: number;
	col: number;
	rows: number;
	cols: number;
}

const isFreezeStart = (raw: unknown): boolean =>
	isRecord(raw) &&
	isInt(raw.row, 1_048_575) &&
	isInt(raw.col, 16_383) &&
	isInt(raw.rows, 1_048_576) &&
	isInt(raw.cols, 16_384);

const VIEW: readonly Setting[] = [
	{
		key: 'freeze',
		read: (sheet) =>
			sheet.view.freeze && {
				rows: sheet.view.freeze.rows,
				cols: sheet.view.freeze.cols,
			},
		decode: (raw) =>
			isRecord(raw) && isInt(raw.rows, 1_048_576) && isInt(raw.cols, 16_384)
				? { rows: raw.rows, cols: raw.cols }
				: undefined,
		put: (sheet, value) => {
			setView(sheet, 'freeze', value);
			// Frozen panes and a split exclude each other; with both set at once, the panes win.
			if (value) setView(sheet, 'split', undefined);
		},
	},
	{
		// After `freeze`, whose counts it has to match: one left by an earlier pane says nothing.
		key: 'freezeStart',
		read: ({ view: { freeze } }) =>
			freeze?.start && { ...freeze.start, rows: freeze.rows, cols: freeze.cols },
		decode: (raw) => (isFreezeStart(raw) ? raw : undefined),
		put: (sheet, value) => {
			const { freeze } = sheet.view;
			if (!freeze) return;
			const start = value as FreezeStart | undefined;
			const own = start?.rows === freeze.rows && start.cols === freeze.cols;
			setView(sheet, 'freeze', freezeFrom(freeze.rows, freeze.cols, own ? start : undefined));
		},
	},
	{
		// The split's scroll position and pane selections are each user's own.
		key: 'split',
		read: (sheet) => sheet.view.split && { x: sheet.view.split.x, y: sheet.view.split.y },
		decode: (raw) =>
			isRecord(raw) && isNum(raw.x) && isNum(raw.y) ? { x: raw.x, y: raw.y } : undefined,
		put: (sheet, value) =>
			setView(
				sheet,
				'split',
				value && !sheet.view.freeze ? { ...sheet.view.split, ...value } : undefined,
			),
	},
	flag('grid', 'showGridLines'),
	flag('heads', 'showHeaders'),
	flag('zeros', 'showZeros'),
	flag('rtl', 'rightToLeft'),
	flag('fx', 'showFormulas'),
];

/** A filter without the `filterColumn` XML as read, which belongs to the peer that read it. */
function encodeFilter(filter: AutoFilter): AutoFilter {
	const out = clone(filter);
	for (const column of out.columns ?? []) delete column.sourceXml;
	return out;
}

function decodeFilter(raw: unknown, local: AutoFilter | undefined): AutoFilter | undefined {
	if (
		!isRecord(raw) ||
		!isArea(raw.range) ||
		!optional(raw.uid, (v) => isText(v, 255)) ||
		!optional(raw.sortState, isSort) ||
		!optional(raw.columns, isColumns)
	)
		return undefined;
	const filter = clone(raw) as unknown as AutoFilter;
	// The writer keeps a column's XML as read only while its criteria still match it.
	for (const column of filter.columns ?? []) {
		const xml = local?.columns?.find((c) => c.offset === column.offset)?.sourceXml;
		if (xml !== undefined) column.sourceXml = xml;
	}
	return filter;
}

const MARGINS = ['left', 'right', 'top', 'bottom', 'header', 'footer'];
const PAGE: Checks = {
	orientation: oneOf('portrait', 'landscape'),
	pageOrder: oneOf('downThenOver', 'overThenDown'),
	margins: (raw) =>
		isRecord(raw) &&
		Object.keys(raw).length === MARGINS.length &&
		MARGINS.every((side) => isNum(raw[side], 0, 100)),
	printArea: isArea,
	...checkEach(
		(raw) => isText(raw, 8192),
		'header footer evenHeader evenFooter firstHeader firstFooter',
	),
	...checkEach(isBool, 'differentFirst differentOddEven scaleWithDoc alignWithMargins'),
	...checkEach(
		(raw) => isNum(raw, -32_768, 32_767),
		'firstPageNumber paperSize scale fitToWidth fitToHeight',
	),
};
const PRINT = checkEach(isBool, 'gridLines headings horizontalCentered verticalCentered');

/** A password hash a peer wrote (verification work is bounded where it is checked). */
export const isModernHash = (raw: unknown): boolean =>
	isRecord(raw) &&
	isText(raw.algorithmName, 64) &&
	isText(raw.hashValue, 1024) &&
	isText(raw.saltValue, 1024) &&
	optional(raw.spinCount, (v) => isInt(v, 10_000_000));

const isProtection = (raw: unknown): raw is SheetProtection =>
	isRecord(raw) &&
	isBool(raw.sheet) &&
	optional(raw.passwordHash, (v) => isText(v, 16)) &&
	optional(raw.modernHash, isModernHash) &&
	optional(
		raw.odfKey,
		(v) =>
			isRecord(v) && (v.algorithm === 'SHA-1' || v.algorithm === 'SHA-256') && isText(v.key, 64),
	) &&
	optional(
		raw.allow,
		(v) =>
			Array.isArray(v) && v.length <= 32 && v.every((a) => isText(a, 64) && /^[A-Za-z]+$/.test(a)),
	);

/** An optional sheet field shared as a plain copy. */
const field = <K extends 'sortState' | 'pageSetup' | 'printOptions' | 'protection'>(
	key: string,
	name: K,
	check: (raw: unknown) => boolean,
): Setting => ({
	key,
	read: (sheet) => (sheet[name] === undefined ? undefined : clone(sheet[name])),
	decode: (raw) => (check(raw) ? clone(raw) : undefined),
	put: (sheet, value) => {
		if (value === undefined) delete sheet[name];
		else sheet[name] = value as Worksheet[K];
	},
});

const isPriority = (v: unknown): boolean => isInt(v, 2 ** 31) && v > 0;

const isKept = (raw: unknown): raw is Record<string, number> =>
	isRecord(raw) &&
	small(raw, 262_144) &&
	Object.entries(raw).every(([id, now]) => isRuleId(id) && isPriority(now));

/** The icon rules of the model that an earlier release has as read, by their ids. */
const namedRules = (sheet: Worksheet) =>
	sheet.conditionalFormats.flatMap(({ rules }) =>
		rules.flatMap((rule) =>
			rule.type === 'iconSet' && rule.extensionId && isRuleId(rule.extensionId)
				? [[rule.extensionId, rule] as const]
				: [],
		),
	);

/**
 * Gives the icon rules that an earlier release has as read the numbers `kept` has for them: that is
 * where such a release writes them when somebody there changes the other rules. Call it after the
 * rules and the settings were read; returns whether a number changed.
 */
export function numberRules(props: Y.Map<unknown>, sheet: Worksheet): boolean {
	const kept = props.get(KEPT.key);
	const named = isKept(kept) ? namedRules(sheet) : [];
	if (!named.length) return false;
	const shared = new Map(Object.entries(kept as Record<string, number>));
	const others = new Map(Object.entries(sheet.keptRules ?? {}));
	let changed = false;
	for (const [id, rule] of named) {
		// It is a rule of the model here, and not one of somebody else's package.
		if (others.get(id)?.[0] === 0) others.delete(id);
		const now = shared.get(id);
		if (now === rule.priority || !isAmount(now)) continue;
		rule.priority = now!;
		changed = true;
	}
	if (sheet.keptRules && others.size < Object.keys(sheet.keptRules).length)
		sheet.keptRules = Object.fromEntries(others);
	return changed;
}

const KEPT: Setting = {
	key: 'kept',
	read: (sheet) => {
		const kept = Object.entries(sheet.keptRules ?? {}).map(([id, [, now]]) => [id, now] as const);
		const all = [...kept, ...namedRules(sheet).map(([id, rule]) => [id, rule.priority] as const)];
		// One number that is none would have the others refused with it.
		const sound = all.filter(([, now]) => isPriority(now));
		return sound.length ? Object.fromEntries(sound) : undefined;
	},
	decode: (raw) => (isKept(raw) ? raw : undefined),
	put: (sheet, value) => {
		const shared = (value ?? {}) as Record<string, number>;
		const next: Record<string, readonly [number, number]> = {};
		for (const [id, now] of Object.entries(shared)) next[id] = [0, now];
		// Without numbers in the room, the rules have those they were read with again.
		for (const [id, [read, now]] of Object.entries(sheet.keptRules ?? {}))
			next[id] = [read, shared[id] ?? (value ? now : read || now)];
		sheet.keptRules = next;
	},
};

const SETTINGS: readonly Setting[] = [
	{
		key: 'af',
		read: (sheet) => (sheet.autoFilter ? encodeFilter(sheet.autoFilter) : undefined),
		decode: (raw, sheet) => decodeFilter(raw, sheet.autoFilter),
		put: (sheet, value) => {
			if (value === undefined) delete sheet.autoFilter;
			else sheet.autoFilter = value as AutoFilter;
		},
	},
	field('sort', 'sortState', isSort),
	...VIEW,
	field('page', 'pageSetup', (raw) => isRecord(raw) && pass(raw, PAGE) && small(raw, 65_536)),
	field('print', 'printOptions', (raw) => isRecord(raw) && pass(raw, PRINT)),
	field('prot', 'protection', isProtection),
	KEPT,
];

/** The `props` keys that hold settings (a change to them is not a change to the sheet list). */
export const SETTING_KEYS: ReadonlySet<string> = new Set(SETTINGS.map((s) => s.key));

const valuesOf = (sheet: Worksheet) => SETTINGS.map(({ read }) => read(sheet));

/** Whether a setting is not the one of a new sheet. */
export const hasSettings = (sheet: Worksheet): boolean =>
	!jsonEqual(valuesOf(sheet), valuesOf(createWorksheet('', 1)));

/**
 * Writes the sheet's settings into its `props` map where they differ; with `own`, only those the
 * room has not got.
 */
export function writeSettings(props: Y.Map<unknown>, sheet: Worksheet, own = false): void {
	for (const { key, read } of SETTINGS)
		if (!own || !props.has(key)) setIfChanged(props, key, read(sheet));
}

/**
 * Reads the shared settings into `sheet`; returns whether any changed. A malformed entry is left
 * out (the local value stays) and named to `refuse`. With `own`, settings the room has not got stay.
 */
export function applySettings(
	props: Y.Map<unknown>,
	sheet: Worksheet,
	refuse?: (field: string) => void,
	own = false,
): boolean {
	let changed = false;
	for (const setting of SETTINGS) {
		const raw = props.get(setting.key);
		const before = setting.read(sheet);
		if (jsonEqual(raw, before) || (own && raw === undefined)) continue;
		const value = raw === undefined ? undefined : attempt(() => setting.decode(raw, sheet));
		if (raw !== undefined && value === undefined) {
			refuse?.(setting.key);
			continue;
		}
		setting.put(sheet, value);
		if (!jsonEqual(before, setting.read(sheet))) changed = true;
	}
	return changed;
}

/** The settings of a sheet as one value, for what keeps a copy of them (a custom view). */
export const SETTING_CODEC = {
	encode: (sheet: Worksheet): Record<string, unknown> => {
		const out = new Map<string, unknown>();
		writeSettings(out as unknown as Y.Map<unknown>, sheet);
		return Object.fromEntries(out);
	},
	/** False when one of them cannot be used. */
	decode: (raw: Record<string, unknown>, sheet: Worksheet): boolean => {
		let usable = true;
		applySettings(new Map(Object.entries(raw)) as unknown as Y.Map<unknown>, sheet, () => {
			usable = false;
		});
		return usable;
	},
};
