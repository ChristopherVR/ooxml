import { localPreference } from '../dialog/local-preference';
import { closeRibbonOverflow, refitRibbon } from './ribbon-overflow';
import { panelsOf } from './ribbon-tab-api';
import { ribbonControlId } from './ribbon-visibility';

/**
 * The user's own Customize Ribbon layout, kept on this device like Word's: the commands they
 * hid, the order of the groups on each tab and the order of the commands in each group. Keys
 * are stable: a tab by its key (`home`), a group by `<tab>:<English group name>` and a command by
 * its action id, so a locale change or a new release keeps the layout.
 */
export interface RibbonLayout {
	readonly hidden: readonly string[];
	/** Group keys per tab key, in the order the user chose. */
	readonly groups: Readonly<Record<string, readonly string[]>>;
	/** Command ids per group key, in the order the user chose. */
	readonly commands: Readonly<Record<string, readonly string[]>>;
}

export const EMPTY_RIBBON_LAYOUT: RibbonLayout = { hidden: [], groups: {}, commands: {} };

/** The localStorage key of the layout. */
export const RIBBON_LAYOUT_KEY = 'ooxml.docx.ribbonLayout';
const LIMIT = 2000;

const ids = (value: unknown): string[] =>
	Array.isArray(value)
		? [...new Set(value.filter((id): id is string => typeof id === 'string' && id.length < 200))]
		: [];

function lists(value: unknown): Record<string, string[]> {
	if (!value || typeof value !== 'object' || Array.isArray(value)) return {};
	const out: Record<string, string[]> = {};
	for (const [key, list] of Object.entries(value).slice(0, LIMIT))
		if (key.length < 200 && key !== '__proto__') out[key] = ids(list).slice(0, LIMIT);
	return out;
}

/** Reads a stored layout, dropping anything malformed. */
export function normalizeRibbonLayout(value: unknown): RibbonLayout {
	if (!value || typeof value !== 'object') return EMPTY_RIBBON_LAYOUT;
	const raw = value as Record<string, unknown>;
	return {
		hidden: ids(raw.hidden).slice(0, LIMIT),
		groups: lists(raw.groups),
		commands: lists(raw.commands),
	};
}

const preference = localPreference(RIBBON_LAYOUT_KEY, normalizeRibbonLayout);
export const readRibbonLayout = preference.get;
export const writeRibbonLayout = preference.set;

const GROUP_ORDER = 'dveGroupOrder';
const COMMAND_ORDER = 'dveCommandOrder';
/** Controls whose action id names a command, as Customize Ribbon lists them. */
export const LISTED_CONTROLS =
	'button[aria-label]:not(.ribbon-launcher):not(.ribbon-overflow-button):not(.style-tile), select[aria-label], input[aria-label]';
/** Wrappers that carry one command made of several elements; they move as one. */
const COMPOUND =
	'.ribbon-split, .ribbon-command-split, .ribbon-split-inline, .ribbon-menu, .ribbon-combo, .ribbon-spinner';

export const groupKey = (panel: HTMLElement, group: HTMLElement): string =>
	`${panel.dataset.ribbonTab ?? ''}:${group.dataset.label ?? ''}`;

/** The groups of a tab, in their current order. */
export const groupsOf = (panel: HTMLElement): HTMLElement[] => [
	...panel.querySelectorAll<HTMLElement>(':scope > .ribbon-group'),
];

/** The id of each command control in `root`, with the control. */
function commandControls(root: HTMLElement): Array<{ id: string; control: HTMLElement }> {
	return [...root.querySelectorAll<HTMLElement>(LISTED_CONTROLS)].flatMap((control) => {
		const id = ribbonControlId(control);
		return id ? [{ id, control }] : [];
	});
}

/**
 * The movable pieces of a group: each command, or the wrapper that draws it with its caret or
 * menu, keyed by its first command's id. A move swaps two pieces, so every row and stack keeps
 * as many pieces as it had and the group's shape stays Word's.
 */
export function commandUnits(group: HTMLElement): Array<{ id: string; unit: HTMLElement }> {
	const units: Array<{ id: string; unit: HTMLElement }> = [];
	const seen = new Set<HTMLElement>();
	for (const { id, control } of commandControls(group)) {
		let unit = control.closest<HTMLElement>(COMPOUND) ?? control;
		if (!group.contains(unit) || unit === group) unit = control;
		if (seen.has(unit)) continue;
		seen.add(unit);
		units.push({ id, unit });
	}
	return units;
}

/** Gives each element its default position once, so a reset can put it back. */
function stamp(elements: readonly HTMLElement[], key: string): void {
	elements.forEach((element, index) => {
		if (element.dataset[key] !== undefined) return;
		// An element added after the first pass (the Styles group) sits just before its neighbour.
		const next = elements.slice(index + 1).find((item) => item.dataset[key] !== undefined);
		const previous = elements
			.slice(0, index)
			.reverse()
			.find((item) => item.dataset[key] !== undefined);
		const value = next
			? Number(next.dataset[key]) - 0.001
			: previous
				? Number(previous.dataset[key]) + 1
				: index;
		element.dataset[key] = String(value);
	});
}

/**
 * The order the layout asks for: the default order, with the listed keys placed in the slots
 * the listed keys take in it, in the saved order. Keys the layout does not name keep their slot.
 */
function ordered<T>(
	items: readonly T[],
	keyOf: (item: T) => string,
	saved: readonly string[] | undefined,
	position: (item: T) => number,
): T[] {
	const base = [...items].sort((a, b) => position(a) - position(b));
	if (!saved?.length) return base;
	const rank = new Map(saved.map((key, index) => [key, index]));
	const listed = base.filter((item) => rank.has(keyOf(item)));
	listed.sort((a, b) => rank.get(keyOf(a))! - rank.get(keyOf(b))!);
	let next = 0;
	return base.map((item) => (rank.has(keyOf(item)) ? listed[next++]! : item));
}

/** Puts `order` into the places `current` takes in the tree, wherever those places are. */
function place(current: readonly HTMLElement[], order: readonly HTMLElement[]): void {
	if (current.every((element, index) => element === order[index])) return;
	const marks = current.map((element) => {
		const mark = element.ownerDocument.createComment('');
		element.replaceWith(mark);
		return mark;
	});
	marks.forEach((mark, index) => mark.replaceWith(order[index]!));
}

/** Arranges the groups and commands of every tab as `layout` says (the default order when empty). */
export function applyRibbonOrder(toolbar: HTMLElement, layout: RibbonLayout): void {
	for (const panel of panelsOf(toolbar)) {
		const groups = groupsOf(panel);
		stamp(groups, GROUP_ORDER);
		const tab = panel.dataset.ribbonTab ?? '';
		place(
			groups,
			ordered(
				groups,
				(group) => groupKey(panel, group),
				layout.groups[tab],
				(group) => Number(group.dataset[GROUP_ORDER]),
			),
		);
		for (const group of groups) {
			const units = commandUnits(group);
			const elements = units.map(({ unit }) => unit);
			stamp(elements, COMMAND_ORDER);
			place(
				elements,
				ordered(
					units,
					({ id }) => id,
					layout.commands[groupKey(panel, group)],
					({ unit }) => Number(unit.dataset[COMMAND_ORDER]),
				).map(({ unit }) => unit),
			);
		}
	}
}

/** `keys` with `key` swapped with its neighbour `by` places away; unchanged at either end. */
export function moveKey(keys: readonly string[], key: string, by: -1 | 1): string[] {
	const next = [...keys];
	const from = next.indexOf(key);
	const to = from + by;
	if (from < 0 || to < 0 || to >= next.length) return next;
	[next[from], next[to]] = [next[to]!, next[from]!];
	return next;
}

/** Writes the layout, arranges the ribbon with it and lets the ribbon fold its groups again. */
export function arrangeRibbon(ribbon: HTMLElement, layout: RibbonLayout): void {
	writeRibbonLayout(layout);
	closeRibbonOverflow();
	applyRibbonOrder(ribbon, layout);
	refitRibbon(ribbon);
}
