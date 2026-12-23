/**
 * How the value of a form control changes, by a macro or by the user, and which of its events
 * that raises, in order. A change returns its events; whoever made it runs their handlers.
 */
import { checkRows, formString, groupOf, type Control } from './form-control-state';
import { VbaHostError } from './host-objects';

export type FormEventType = 'Change' | 'Click' | 'SpinUp' | 'SpinDown' | 'Scroll';
export type FormEvent = readonly [control: Control, type: FormEventType];
/** The events an assignment in code can raise. */
export type CodeEvent = readonly [control: Control, type: 'Change' | 'Click'];

/** What a user does to a control. */
export type VbaUserFormAction =
	/** The whole text of a text box or an editable combo box. Line breaks of any kind reach the
	 * macro as `vbCrLf`. */
	| { readonly kind: 'text'; readonly value: string }
	/** Presses a command, check, option or toggle button. */
	| { readonly kind: 'press' }
	/** Selects exactly these rows, in order: at most one unless the list allows several. */
	| {
			readonly kind: 'select';
			readonly rows: readonly number[];
			/** The row a multi-select list moved to, which `ListIndex` reports. */
			readonly active?: number;
	  }
	| { readonly kind: 'spin'; readonly up: boolean }
	/** Moves a scroll bar; `done` is false while the user still holds the scroll box. */
	| { readonly kind: 'scroll'; readonly value: number; readonly done: boolean };

/** The value a scroll box had when the user took hold of it. */
export type Drags = Map<Control, number>;

const badValue = (): never => {
	throw new VbaHostError(380);
};

function changed(c: Control, value: Control['value']): CodeEvent[] {
	if (c.value === value) return [];
	c.value = value;
	return [[c, 'Change']];
}

/** Assigns `Value`. Null deselects a list and is the third state of a check box or toggle button. */
export function assignValue(
	form: readonly Control[],
	c: Control,
	value: Control['value'],
): CodeEvent[] {
	switch (c.kind) {
		case 'CheckBox':
		case 'ToggleButton': {
			const events = changed(c, value);
			return events.length && value !== null ? [...events, [c, 'Click']] : events;
		}
		case 'OptionButton': {
			if (c.value === value) return [];
			const others = value === true ? groupOf(form, c).filter((o) => o !== c) : [];
			const events = others.flatMap((other) => changed(other, false));
			events.push(...changed(c, value));
			if (value === true) events.push([c, 'Click']);
			return events;
		}
		case 'CommandButton':
			return value === true ? [[c, 'Click']] : [];
		case 'SpinButton':
		case 'ScrollBar': {
			if (typeof value !== 'number' || clamp(c, value) !== value) return badValue();
			return changed(c, value);
		}
		case 'ListBox': {
			if (c.multiSelect) return badValue();
			const row = value === null ? -1 : c.list.indexOf(String(value));
			return row < 0 && value !== null ? badValue() : selectRow(c, row);
		}
		case 'ComboBox':
			return assignText(c, formString(value));
		default:
			return changed(c, formString(value));
	}
}

function assignText(c: Control, value: string): CodeEvent[] {
	const row = c.list.indexOf(value);
	if (c.style === 2 && row < 0 && value) return badValue();
	if (c.value === value) return [];
	c.listIndex = row;
	// Text that several rows share does not say which of them is meant.
	const definite = row >= 0 && c.list.indexOf(value, row + 1) < 0;
	return [...changed(c, value), ...(definite ? [[c, 'Click'] as const] : [])];
}

/** Assigns `ListIndex`. */
export function selectRow(c: Control, row: number): CodeEvent[] {
	if (row < -1 || row >= c.list.length) return badValue();
	if (c.multiSelect) {
		c.listIndex = row;
		return [];
	}
	if (row === c.listIndex) return [];
	c.listIndex = row;
	const events = changed(c, c.list[row] ?? (c.kind === 'ComboBox' ? '' : null));
	return row < 0 ? events : [...events, [c, 'Click']];
}

/** Assigns `Selected(row)`. A row the list does not have is ignored. */
export function selectOne(c: Control, row: number, on: boolean): CodeEvent[] {
	if (row < 0 || row >= c.list.length) return [];
	if (!c.multiSelect) return on || c.listIndex === row ? selectRow(c, on ? row : -1) : [];
	if (c.selected.includes(row) === on) return [];
	c.selected = on
		? [...c.selected, row].sort((a, b) => a - b)
		: c.selected.filter((other) => other !== row);
	return [[c, 'Change']];
}

/** Replaces the rows. `moved` says where a row went, or -1. */
export function replaceRows(
	form: readonly Control[],
	c: Control,
	rows: readonly string[],
	moved: (row: number) => number,
): CodeEvent[] {
	checkRows(form, c, rows);
	const at = (row: number) => (row < 0 ? -1 : moved(row));
	c.list = rows;
	c.selected = c.selected.map(at).filter((row) => row >= 0);
	c.listIndex = at(c.listIndex);
	if (c.kind === 'ListBox') return c.multiSelect ? [] : changed(c, rows[c.listIndex] ?? null);
	if (c.listIndex < 0) c.listIndex = rows.indexOf(String(c.value));
	return c.style === 2 && c.listIndex < 0 ? changed(c, '') : [];
}

/** Assigns a setting that decides how a control works. None of them raises an event. */
export function assignSetting(
	c: Control,
	setting: 'multiSelect' | 'matchEntry' | 'style' | 'orientation' | 'maxLength',
	value: number,
): void {
	const allowed = {
		multiSelect: [0, 1, 2],
		matchEntry: [0, 1, 2],
		style: [0, 2],
		orientation: [-1, 0, 1],
		maxLength: undefined,
	}[setting];
	if (allowed ? !allowed.includes(value) : value < 0) badValue();
	if (setting === 'multiSelect' && !value !== !c.multiSelect)
		// One selection cannot stand for the other kind.
		Object.assign(c, { selected: [], listIndex: -1, value: null });
	Object.assign(c, { [setting]: value });
}

/** Moves an option button to a group. One that is on gives way to the group's own. */
export function assignGroup(form: readonly Control[], c: Control, name: string): void {
	c.groupName = name;
	if (c.value && groupOf(form, c).some((other) => other !== c && other.value)) c.value = false;
}

/** Assigns a bound of a range and keeps its value inside. */
export function assignBound(c: Control, bound: 'min' | 'max', value: number): CodeEvent[] {
	c[bound] = value;
	return changed(c, clamp(c, Number(c.value)));
}

function clamp({ min, max }: Control, value: number): number {
	return Math.min(Math.max(min, max), Math.max(Math.min(min, max), value));
}

/** Applies what the user did to a visible, enabled control. */
export function applyAction(
	form: readonly Control[],
	c: Control,
	action: VbaUserFormAction,
	drags: Drags,
): readonly FormEvent[] {
	switch (action.kind) {
		case 'text': {
			if (c.kind !== 'TextBox' && (c.kind !== 'ComboBox' || c.style === 2)) break;
			// Text a macro made too long can be edited, but not made longer.
			const [value, prior] = [action.value, String(c.value)].map((t) =>
				c.multiLine ? t.replace(/\r\n?|\n/g, '\r\n') : t,
			) as [string, string];
			const text = formString(value, Math.max(c.maxLength || 32767, prior.length));
			return c.kind === 'TextBox' ? changed(c, text) : assignText(c, text);
		}
		case 'press':
			switch (c.kind) {
				case 'CommandButton':
				case 'OptionButton':
					return assignValue(form, c, true);
				case 'CheckBox':
				case 'ToggleButton':
					return assignValue(form, c, !c.value);
			}
			break;
		case 'select': {
			const { rows, active } = action;
			if (c.kind !== 'ListBox' && c.kind !== 'ComboBox') break;
			if (!rows.every(Number.isInteger)) return badValue();
			if (!c.multiSelect) return rows.length > 1 ? badValue() : selectRow(c, rows[0] ?? -1);
			if (rows.some((row, i) => !(row > (rows[i - 1] ?? -1) && row < c.list.length)))
				return badValue();
			if (
				active !== undefined &&
				!(Number.isInteger(active) && active >= 0 && active < c.list.length)
			)
				return badValue();
			const before = new Set(c.selected);
			const after = new Set(rows);
			const differ = [...before, ...after].filter((row) => before.has(row) !== after.has(row));
			c.listIndex = active ?? differ.at(-1) ?? c.listIndex;
			if (!differ.length) return [];
			c.selected = [...rows];
			return [[c, 'Change']];
		}
		case 'spin': {
			if (c.kind !== 'SpinButton') break;
			const step = action.up ? c.smallChange : -c.smallChange;
			const events = changed(c, clamp(c, Number(c.value) + step));
			// The arrow is still pressed when the value can go no further.
			return [...events, [c, action.up ? 'SpinUp' : 'SpinDown']];
		}
		case 'scroll': {
			if (c.kind !== 'ScrollBar') break;
			const { value, done } = action;
			if (!Number.isInteger(value) || clamp(c, value) !== value) return badValue();
			const before = drags.get(c) ?? Number(c.value);
			if (!done) {
				drags.set(c, before);
				return changed(c, value).map(() => [c, 'Scroll']);
			}
			drags.delete(c);
			c.value = value;
			return before === value ? [] : [[c, 'Change']];
		}
	}
	throw new VbaHostError(438);
}
