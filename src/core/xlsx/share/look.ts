// What a shared workbook carries of the look of the whole workbook (`xlsx:look`), one entry each,
// last writer wins per entry:
//   calc    calculation mode, iteration and "calculate when opened"
//   colors, fonts
//           the theme's twelve colours, and its two typefaces
//   effects the theme's format scheme (lines, fills and effects), as checked data; 0 when it has
//           something that cannot travel, such as a picture fill: everybody keeps their own then
//   ol/K    outline settings of the sheet with the key K, where they are not the usual ones
//   picture/K, headers/K
//           the background picture of that sheet, and the pictures of its header and footer
//   view/G  the custom view with the id G
//   whole   this room had all of these from the start, so one that is not there is not set
// A peer writes an entry only when its own value changed since the two last agreed. So one that
// cannot be read, or that the room of an older build never had, is not written over.
import { DEFAULT_THEME } from '../workbook';
import type { Workbook, Worksheet } from '../model';
import { hasOnly, isNumber, isRecord, isWhole, sameJson } from './checks';
import { effectsOf, effectsTree } from './look-effects';
import { isOutline, outlineOf, setOutline } from './look-outline';
import { backgroundItem, headerPicturesItem, type LookMedia } from './look-pictures';
import { type SettingCodec, VIEW, dropLostViews, viewItems } from './look-views';
import { isXmlText } from './shape-grammar';

/** What is used of the room's maps. */
export interface SharedEntries {
	get: (key: string) => unknown;
	has: (key: string) => boolean;
	set: (key: string, value: unknown) => unknown;
	delete: (key: string) => unknown;
	keys: () => Iterable<string>;
}

export interface LookHost {
	look: SharedEntries;
	/** The key of each sheet of the workbook, in order. */
	sheetKeys: readonly (string | undefined)[];
	media: LookMedia;
	settings: SettingCodec;
	refuse?: (field: string) => void;
}

export interface LookItem {
	read: () => unknown;
	/** Takes a value of the room, none when the entry was removed; false when it is not usable. */
	put: (raw: unknown) => boolean;
	/** What to call it when it cannot be used; the start of its key by default. */
	field?: string;
	/** What it holds never changes here, so where that differs from the room it has to follow. */
	fixed?: true;
	/** The entry is only there while it is set, so without it there is none. */
	optional?: true;
}

/** What this peer and a room last agreed on: its own value and the room's, as text. */
interface Agreed {
	mine: Map<string, string | undefined>;
	room: Map<string, string | undefined>;
}
const agreements = new WeakMap<SharedEntries, Agreed>();
const agreedWith = (look: SharedEntries): Agreed => {
	let agreed = agreements.get(look);
	if (!agreed) agreements.set(look, (agreed = { mine: new Map(), room: new Map() }));
	return agreed;
};

/** Forgets what belongs to sheets and views that are gone: one that comes back is read again. */
function forget({ mine, room }: Agreed, there: ReadonlySet<string>): void {
	for (const known of [mine, room])
		for (const key of known.keys()) if (!there.has(key)) known.delete(key);
}

const WHOLE = 'whole';
const text = (value: unknown): string | undefined => JSON.stringify(value);

const isCalc = (raw: unknown): raw is { m?: 'manual'; i?: [number, number]; o?: true } =>
	isRecord(raw) &&
	hasOnly(raw, {
		m: (v) => v === 'manual',
		o: (v) => v === true,
		i: (v) =>
			Array.isArray(v) && v.length === 2 && isWhole(v[0], 1, 32_767) && isNumber(v[1], 0, 1e9),
	});

const calcItem = (workbook: Workbook): LookItem => ({
	read: () => ({
		...(workbook.calcMode === 'manual' && { m: 'manual' }),
		...(workbook.iterate && { i: [workbook.iterate.count, workbook.iterate.delta] }),
		...(workbook.fullCalcOnLoad && { o: true }),
	}),
	put: (raw) => {
		if (!isCalc(raw)) return false;
		delete workbook.calcMode;
		delete workbook.iterate;
		delete workbook.fullCalcOnLoad;
		if (raw.m) workbook.calcMode = raw.m;
		if (raw.i) workbook.iterate = { count: raw.i[0], delta: raw.i[1] };
		if (raw.o) workbook.fullCalcOnLoad = true;
		return true;
	},
});

const isColors = (raw: unknown): raw is string[] =>
	Array.isArray(raw) &&
	raw.length === DEFAULT_THEME.colors.length &&
	raw.every((color) => typeof color === 'string' && /^[\da-f]{6}$/i.test(color));
const isTypeface = (raw: unknown): boolean => raw === '' || isXmlText(raw, 255);

/** A part of the theme. The theme is replaced, not changed: what was drawn with it hangs on it. */
const setTheme = (workbook: Workbook, part: Partial<Workbook['theme']>): true => {
	workbook.theme = { ...workbook.theme, ...part };
	return true;
};

const colorsItem = (workbook: Workbook): LookItem => ({
	read: () => [...workbook.theme.colors],
	put: (raw) => isColors(raw) && setTheme(workbook, { colors: [...raw] }),
});

const fontsItem = (workbook: Workbook): LookItem => ({
	read: () => [workbook.theme.majorFont, workbook.theme.minorFont],
	put: (raw) => {
		if (!Array.isArray(raw) || raw.length !== 2 || !raw.every(isTypeface)) return false;
		const [majorFont, minorFont] = raw as [string, string];
		return setTheme(workbook, { majorFont, minorFont });
	},
});

/** The effects of a workbook that cannot travel, as it last had them. */
const staying = new WeakMap<Workbook, NonNullable<Workbook['theme']['formatScheme']>>();

const effectsItem = (workbook: Workbook): LookItem => ({
	read: () => {
		const { formatScheme } = workbook.theme;
		const tree = formatScheme && effectsTree(formatScheme);
		if (formatScheme && !tree) staying.set(workbook, formatScheme);
		return formatScheme && (tree ?? 0);
	},
	put: (raw) => {
		// Whoever has effects that stay here gets them again when their change is undone.
		if (raw === 0) {
			const formatScheme = staying.get(workbook);
			return !formatScheme || setTheme(workbook, { formatScheme });
		}
		const formatScheme = effectsOf(raw);
		if (!formatScheme) return false;
		return setTheme(workbook, { formatScheme });
	},
});

const outlineItem = (sheet: Worksheet): LookItem => ({
	optional: true,
	read: () => outlineOf(sheet),
	put: (raw) => {
		if (raw !== undefined && !isOutline(raw)) return false;
		setOutline(sheet, raw);
		return true;
	},
});

/** Every entry the workbook has a place for, by its key. */
function* itemsOf(workbook: Workbook, host: LookHost): Generator<[key: string, item: LookItem]> {
	yield ['calc', calcItem(workbook)];
	yield ['colors', colorsItem(workbook)];
	yield ['fonts', fontsItem(workbook)];
	yield ['effects', effectsItem(workbook)];
	for (const [index, sheet] of workbook.sheets.entries()) {
		const key = host.sheetKeys[index];
		if (key === undefined || sheet.carriedSheet) continue;
		yield [`ol/${key}`, outlineItem(sheet)];
		yield [`picture/${key}`, backgroundItem(sheet, host.media)];
		yield [`headers/${key}`, headerPicturesItem(sheet, host.media)];
	}
	// One that was deleted here is neither in the workbook nor, unless it was shared, in the room.
	const views = [...host.look.keys(), ...agreedWith(host.look).mine.keys()];
	yield* viewItems(workbook, views, host.sheetKeys, host.settings);
}

/** Notes what this peer has, on joining a room that shares none of it. */
export function noteLook(workbook: Workbook, host: LookHost): void {
	const { mine } = agreedWith(host.look);
	for (const [key, item] of itemsOf(workbook, host)) mine.set(key, text(item.read()));
}

/**
 * Whether something changed since `noteLook`, which makes the room share these. What was there
 * before is written first, so that undoing the change gives it back.
 */
export function startLook(workbook: Workbook, host: LookHost): boolean {
	const { mine, room } = agreedWith(host.look);
	let changed = false;
	for (const [key, item] of itemsOf(workbook, host)) {
		const before = mine.get(key);
		if (before === text(item.read())) continue;
		changed = true;
		if (before === undefined || host.look.has(key)) continue;
		host.look.set(key, JSON.parse(before));
		room.set(key, before);
	}
	return changed;
}

/** Writes what changed here; with `full`, also removes what belongs to sheets that are gone. */
export function writeLook(workbook: Workbook, host: LookHost, full: boolean): void {
	const { look, sheetKeys } = host;
	const agreed = agreedWith(look);
	const { mine, room } = agreed;
	const there = new Set<string>();
	for (const [key, item] of itemsOf(workbook, host)) {
		there.add(key);
		const value = item.read();
		const now = text(value);
		if (now === mine.get(key)) continue;
		if (now === undefined && look.has(WHOLE)) look.delete(key);
		// Elsewhere nothing would tell the others that it is gone, rather than never shared.
		else if (now === undefined) look.set(key, null);
		else if (now !== text(look.get(key))) look.set(key, value);
		mine.set(key, now);
		room.set(key, text(look.get(key)));
	}
	forget(agreed, there);
	if (!full) return;
	const live = new Set(sheetKeys);
	for (const key of [...look.keys()]) {
		const cut = key.indexOf('/');
		if (cut > 0 && !key.startsWith(VIEW) && !live.has(key.slice(cut + 1))) look.delete(key);
	}
}

/** Reads what changed in the room; `adopt` when it is read for the first time. */
export function applyLook(workbook: Workbook, host: LookHost, adopt: boolean): boolean {
	const { look, refuse } = host;
	const agreed = agreedWith(look);
	const { mine, room } = agreed;
	const whole = look.has(WHOLE);
	let changed = false;
	const there = new Set<string>();
	for (const [key, item] of itemsOf(workbook, host)) {
		there.add(key);
		const entry = look.get(key);
		const raw = entry ?? undefined;
		const sent = text(entry);
		// A sheet that came back may still have here what the room no longer has.
		const back = whole && !mine.has(key);
		if (sent === room.get(key) && !adopt && !back) {
			// Its sheets came later, or have other ids now.
			const now = item.fixed && raw !== undefined ? text(item.read()) : undefined;
			if (now === undefined || now === sent) continue;
		}
		if (
			raw === undefined &&
			!(item.optional && (entry === null || (whole && (adopt || back)) || room.has(key)))
		) {
			// A room of an older build says nothing about it: what is here stays, and is known.
			if (adopt) mine.set(key, text(item.read()));
			continue;
		}
		const before = item.read();
		if (!sameJson(raw, before)) {
			if (!item.put(raw)) {
				refuse?.(item.field ?? key.replace(/\/.*/, ''));
				mine.set(key, text(before));
				continue;
			}
			changed ||= !sameJson(before, item.read());
		}
		mine.set(key, text(item.read()));
		room.set(key, sent);
	}
	dropLostViews(workbook);
	forget(agreed, there);
	return changed;
}
