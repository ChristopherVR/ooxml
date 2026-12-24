import type { VbaUserFormControlDesign } from '../types';
import { VbaHostError } from './host-objects';
import type { VbaHostMember } from './protocol';
import { VBA_NAME, VbaProtocolError } from './wire';

export type VbaUserFormControlKind = VbaUserFormControlDesign['kind'];

/** A control as the design supplies it. Only its kind's own properties have an effect. */
export interface VbaUserFormControl {
	readonly name: string;
	readonly kind: VbaUserFormControlKind;
	readonly caption?: string;
	/** Text, True, False or Null for a button that holds a state, or a whole number for a range. */
	readonly value?: string | boolean | number | null;
	readonly enabled?: boolean;
	readonly visible?: boolean;
	readonly tag?: string;
	readonly controlTipText?: string;
	readonly tabStop?: boolean;
	/** Most characters a user may type; 0 sets no limit of its own. */
	readonly maxLength?: number;
	/** A text box of several lines. The next three have an effect only in one. */
	readonly multiLine?: boolean;
	readonly wordWrap?: boolean;
	/** Enter starts a new line instead of leaving the text box. */
	readonly enterKeyBehavior?: boolean;
	/** Tab types a tab instead of leaving the text box. */
	readonly tabKeyBehavior?: boolean;
	/** Option buttons with one group name exclude each other. */
	readonly groupName?: string;
	/** The first rows of a list box or combo box; macros usually fill them with AddItem. */
	readonly list?: readonly string[];
	readonly multiSelect?: 0 | 1 | 2;
	/** 2 restricts a combo box to its list. */
	readonly style?: 0 | 2;
	readonly matchRequired?: boolean;
	/** How a list searches while the user types: 0 by first letter, 1 by all that was typed, 2 not. */
	readonly matchEntry?: 0 | 1 | 2;
	readonly min?: number;
	readonly max?: number;
	readonly smallChange?: number;
	readonly largeChange?: number;
	/** -1 follows the control's shape, 0 is vertical and 1 horizontal. */
	readonly orientation?: -1 | 0 | 1;
}

export interface VbaUserFormControlState extends Required<VbaUserFormControl> {
	/** The selected row, or in a multi-select list the row last moved to; -1 for none. */
	readonly listIndex: number;
	/** The selected rows of a multi-select list, in order. */
	readonly selected: readonly number[];
}

export type Control = {
	-readonly [K in keyof VbaUserFormControlState]: VbaUserFormControlState[K];
};

/** What the lists of one form may hold together. A form that reaches it raises error 7. */
const MAX_ROWS = 10_000;
const MAX_ROW_CHARS = 1024 * 1024;

const property = (as: NonNullable<VbaHostMember['as']>) => (name: string) =>
	({ name, get: true, let: true, params: [], as }) satisfies VbaHostMember;
export const text = property('text');
export const flag = property('flag');
const long = property('long');
const read = (name: string): VbaHostMember => ({ name, get: true, params: [] });

const button = [text('Caption'), flag('Value')];
const list = [
	text('Text'),
	text('Value'),
	long('ListIndex'),
	long('MatchEntry'),
	read('ListCount'),
	{ ...text('List'), params: ['Index', 'Column'] },
	{ name: 'AddItem', call: true, params: ['Item', 'Index'], as: 'text' },
	{ name: 'RemoveItem', call: true, params: ['Index'], required: 1, as: 'long' },
	{ name: 'Clear', call: true, params: [] },
] satisfies VbaHostMember[];
const range = [long('Value'), long('Min'), long('Max'), long('SmallChange'), long('Orientation')];

/** The members of each kind beside those every control has. */
export const CONTROL_MEMBERS: Readonly<Record<VbaUserFormControlKind, readonly VbaHostMember[]>> = {
	Label: [text('Caption')],
	CommandButton: button,
	TextBox: [
		text('Text'),
		text('Value'),
		long('MaxLength'),
		flag('MultiLine'),
		flag('WordWrap'),
		flag('EnterKeyBehavior'),
		flag('TabKeyBehavior'),
	],
	CheckBox: button,
	ToggleButton: button,
	OptionButton: [...button, text('GroupName')],
	ListBox: [...list, long('MultiSelect'), { ...flag('Selected'), params: ['Index'], required: 1 }],
	ComboBox: [...list, long('Style'), flag('MatchRequired'), read('MatchFound')],
	SpinButton: range,
	ScrollBar: [...range, long('LargeChange')],
};

export function formString(value: unknown, limit = 32767): string {
	if (typeof value !== 'string') throw new VbaHostError(13);
	if (value.length > limit) throw new VbaHostError(380);
	return value;
}

const sizes = new WeakMap<readonly string[], number>();

/** The characters a list holds, counted once for each version of it. */
function size(rows: readonly string[]): number {
	let count = sizes.get(rows);
	if (count === undefined) {
		count = rows.reduce((sum, row) => sum + row.length, 0);
		sizes.set(rows, count);
	}
	return count;
}

/** Refuses `next` as the rows of `control` when the form's lists would hold too much. */
export function checkRows(
	controls: readonly Control[],
	control: Control | undefined,
	next: readonly string[],
): void {
	let rows = next.length;
	let chars = size(next);
	for (const other of controls)
		if (other !== control) {
			rows += other.list.length;
			chars += size(other.list);
		}
	if (rows > MAX_ROWS || chars > MAX_ROW_CHARS)
		throw new VbaHostError(7, 'Out of memory: the lists of this form hold too many items.');
}

/** Option buttons on one form with the same group name. Names ignore case, as VBA's do. */
export function groupOf(controls: readonly Control[], option: Control): Control[] {
	const group = option.groupName.toLowerCase();
	return controls.filter((c) => c.kind === 'OptionButton' && c.groupName.toLowerCase() === group);
}

const invalid = (): never => {
	throw new VbaProtocolError('Invalid control value.');
};
const whole = (value: unknown): value is number =>
	Number.isInteger(value) &&
	(value as number) >= -2_147_483_648 &&
	(value as number) <= 2_147_483_647;

function initialValue(c: VbaUserFormControl, min: number, max: number): Control['value'] {
	const { value } = c;
	switch (c.kind) {
		case 'CheckBox':
		case 'ToggleButton':
		case 'OptionButton':
			return value === undefined
				? false
				: typeof value === 'boolean' || value === null
					? value
					: invalid();
		case 'SpinButton':
		case 'ScrollBar': {
			const [low, high] = min < max ? [min, max] : [max, min];
			if (value === undefined) return Math.min(high, Math.max(low, 0));
			return whole(value) && value >= low && value <= high ? value : invalid();
		}
		case 'TextBox':
		case 'ComboBox':
			return formString(value ?? '');
		case 'ListBox':
			return value === undefined || value === null ? null : invalid();
		default:
			return value === undefined ? '' : invalid();
	}
}

export function validateControls(
	controls: readonly VbaUserFormControl[],
	reserved: readonly VbaHostMember[],
): Control[] {
	const taken = new Set(reserved.map((m) => m.name.toLowerCase()));
	if (controls.length > 128) throw new VbaProtocolError('A form may expose at most 128 controls.');
	const items: Control[] = [];
	for (const c of controls) {
		if (
			!VBA_NAME.test(c.name) ||
			c.name.length > 40 ||
			taken.has(c.name.toLowerCase()) ||
			!Object.hasOwn(CONTROL_MEMBERS, c.kind)
		)
			throw new VbaProtocolError('Invalid, duplicate or reserved UserForm control.');
		taken.add(c.name.toLowerCase());
		const scroll = c.kind === 'ScrollBar';
		const { min = 0, max = scroll ? 32767 : 100, smallChange = 1, largeChange = 1 } = c;
		if (![min, max, smallChange, largeChange].every(whole)) invalid();
		const maxLength = c.maxLength ?? 0;
		if (!whole(maxLength) || maxLength < 0) invalid();
		const rows = (c.list ?? []).map((row) => formString(row));
		if (rows.length && c.kind !== 'ListBox' && c.kind !== 'ComboBox') invalid();
		checkRows(items, undefined, rows);
		const value = initialValue(c, min, max);
		const item: Control = {
			name: c.name,
			kind: c.kind,
			enabled: c.enabled ?? true,
			visible: c.visible ?? true,
			caption: formString(c.caption ?? c.name, 255),
			value,
			tag: formString(c.tag ?? ''),
			controlTipText: formString(c.controlTipText ?? ''),
			tabStop: c.tabStop ?? true,
			maxLength,
			multiLine: c.multiLine ?? false,
			wordWrap: c.wordWrap ?? true,
			enterKeyBehavior: c.enterKeyBehavior ?? false,
			tabKeyBehavior: c.tabKeyBehavior ?? false,
			groupName: formString(c.groupName ?? '', 255),
			list: rows,
			listIndex: c.kind === 'ComboBox' ? rows.indexOf(String(value)) : -1,
			selected: [],
			multiSelect: c.multiSelect ?? 0,
			style: c.style ?? 0,
			matchRequired: c.matchRequired ?? false,
			matchEntry: c.matchEntry ?? 0,
			min,
			max,
			smallChange,
			largeChange,
			orientation: c.orientation ?? -1,
		};
		// A damaged design can mark several buttons of a group.
		if (item.kind === 'OptionButton' && value && groupOf(items, item).some((o) => o.value))
			item.value = false;
		items.push(item);
	}
	return items;
}
