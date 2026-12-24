import {
	CONTROL_MEMBERS,
	flag,
	formString,
	text,
	type Control,
	type VbaUserFormControlKind,
} from './form-control-state';
import {
	assignBound,
	assignGroup,
	assignSetting,
	assignValue,
	replaceRows,
	selectOne,
	selectRow,
	type CodeEvent,
	type Drags,
} from './form-values';
import { VbaHostError, type VbaHostObjects } from './host-objects';
import { officeCollectionClass, officeIndex, officeLong, officeText } from './office';
import type { VbaWireObject, VbaWireValue } from './wire';

export function formFlag(value: VbaWireValue): boolean {
	return value.t === 'boolean' ? value.v : officeIndex(value) !== 0;
}

export function defineControls(objects: VbaHostObjects) {
	officeCollectionClass(objects, 'Controls');
	objects.defineEnum({
		fmMatchEntryFirstLetter: 0,
		fmMatchEntryComplete: 1,
		fmMatchEntryNone: 2,
		fmMultiSelectSingle: 0,
		fmMultiSelectMulti: 1,
		fmMultiSelectExtended: 2,
		fmStyleDropDownCombo: 0,
		fmStyleDropDownList: 2,
	});
	for (const [name, members] of Object.entries(CONTROL_MEMBERS))
		objects.defineClass({
			name,
			defaultMember: name === 'Label' || name === 'CommandButton' ? 'Caption' : 'Value',
			members: [
				{ name: 'Name', get: true, params: [] },
				flag('Enabled'),
				flag('Visible'),
				text('Tag'),
				text('ControlTipText'),
				...(name === 'Label'
					? []
					: [flag('TabStop'), { name: 'SetFocus', call: true, params: [] }]),
				...members,
			],
		});
}

const given = (value: VbaWireValue | undefined): value is VbaWireValue =>
	!!value && value.t !== 'missing';
const string = (value: VbaWireValue) => {
	if (value.t === 'null') throw new VbaHostError(94);
	return value.t === 'string' ? value.v : formString(undefined);
};
const boolean = (v: boolean): VbaWireValue => ({ t: 'boolean', v });

/** A single-column row and column, or error 381 outside the list. */
function rowAt(c: Control, index: VbaWireValue, column?: VbaWireValue): number {
	const row = officeIndex(index);
	if (row < 0 || row >= c.list.length || (given(column) && officeIndex(column) !== 0))
		throw new VbaHostError(381);
	return row;
}

/** The state behind a property that needs no code of its own, such as `tabStop` for `TabStop`. */
function plain(c: Control, member: string) {
	const key = (member[0]!.toLowerCase() + member.slice(1)) as keyof Control;
	if (!Object.hasOwn(c, key)) throw new VbaHostError(438);
	return key;
}

function readMember(c: Control, member: string, args: readonly VbaWireValue[]): VbaWireValue {
	switch (member) {
		case 'Text':
			return officeText(String(c.value ?? ''));
		case 'ListCount':
			return officeLong(c.list.length);
		case 'MatchFound':
			return boolean(c.listIndex >= 0);
		case 'List': {
			const [index, column] = args;
			if (given(index)) return officeText(c.list[rowAt(c, index, column)]!);
			if (!c.list.length) return { t: 'null' };
			return {
				t: 'array',
				bounds: [
					[0, c.list.length - 1],
					[0, 0],
				],
				items: c.list.map(officeText),
			};
		}
		case 'Selected': {
			const row = officeIndex(args[0]);
			return boolean(c.multiSelect ? c.selected.includes(row) : row >= 0 && row === c.listIndex);
		}
	}
	const value = member === 'Value' && c.kind === 'CommandButton' ? false : c[plain(c, member)];
	switch (typeof value) {
		case 'boolean':
			return boolean(value);
		case 'number':
			return officeLong(value);
		case 'string':
			return officeText(value);
	}
	return { t: 'null' };
}

/** The rows of `List = Array("a", "b")`: one dimension, or two with a single column. */
function rowsOf(value: VbaWireValue): string[] {
	if (value.t !== 'array') throw new VbaHostError(380);
	const [, columns, more] = value.bounds;
	if (!value.bounds.length || more || (columns && columns[0] !== columns[1]))
		throw new VbaHostError(380, 'A list on this form has one column.');
	return value.items.map((item) => formString(string(item)));
}

function assignMember(
	form: readonly Control[],
	c: Control,
	member: string,
	args: readonly VbaWireValue[],
	value: VbaWireValue,
): readonly CodeEvent[] {
	switch (member) {
		case 'Enabled':
		case 'Visible':
		case 'TabStop':
		case 'MatchRequired':
		case 'MultiLine':
		case 'WordWrap':
		case 'EnterKeyBehavior':
		case 'TabKeyBehavior':
			Object.assign(c, { [plain(c, member)]: formFlag(value) });
			return [];
		case 'Tag':
		case 'ControlTipText':
		case 'Caption':
			Object.assign(c, {
				[plain(c, member)]: formString(string(value), member === 'Caption' ? 255 : undefined),
			});
			return [];
		case 'SmallChange':
		case 'LargeChange':
			Object.assign(c, { [plain(c, member)]: officeIndex(value) });
			return [];
		case 'GroupName':
			assignGroup(form, c, formString(string(value), 255));
			return [];
		case 'MultiSelect':
			assignSetting(c, 'multiSelect', officeIndex(value));
			return [];
		case 'MatchEntry':
			assignSetting(c, 'matchEntry', officeIndex(value));
			return [];
		case 'Style':
			assignSetting(c, 'style', officeIndex(value));
			return [];
		case 'Orientation':
			assignSetting(c, 'orientation', officeIndex(value));
			return [];
		case 'MaxLength':
			assignSetting(c, 'maxLength', officeIndex(value));
			return [];
		case 'Text':
			return assignValue(form, c, string(value));
		case 'Value':
			switch (c.kind) {
				case 'CommandButton':
					return assignValue(form, c, formFlag(value));
				case 'CheckBox':
				case 'ToggleButton':
				case 'OptionButton':
					return assignValue(form, c, value.t === 'null' ? null : formFlag(value));
				case 'SpinButton':
				case 'ScrollBar':
					return assignValue(form, c, officeIndex(value));
				case 'ListBox':
					return assignValue(form, c, value.t === 'null' ? null : string(value));
			}
			return assignValue(form, c, string(value));
		case 'ListIndex':
			return selectRow(c, officeIndex(value));
		case 'Selected':
			return selectOne(c, officeIndex(args[0]), formFlag(value));
		case 'List': {
			const [index, column] = args;
			if (!given(index)) return replaceRows(form, c, rowsOf(value), () => -1);
			const rows = [...c.list];
			rows[rowAt(c, index, column)] = formString(string(value));
			return replaceRows(form, c, rows, (row) => row);
		}
		case 'Min':
			return assignBound(c, 'min', officeIndex(value));
		case 'Max':
			return assignBound(c, 'max', officeIndex(value));
	}
	throw new VbaHostError(438);
}

function callMember(
	form: readonly Control[],
	c: Control,
	member: string,
	[first, second]: readonly VbaWireValue[],
): readonly CodeEvent[] {
	switch (member) {
		case 'AddItem': {
			const text = given(first) ? formString(string(first)) : '';
			const at = given(second) ? officeIndex(second) : c.list.length;
			if (at < 0 || at > c.list.length) throw new VbaHostError(5);
			const rows = [...c.list];
			rows.splice(at, 0, text);
			return replaceRows(form, c, rows, (row) => (row < at ? row : row + 1));
		}
		case 'RemoveItem': {
			const at = officeIndex(first);
			if (at < 0 || at >= c.list.length) throw new VbaHostError(5);
			const rows = [...c.list];
			rows.splice(at, 1);
			return replaceRows(form, c, rows, (row) => (row === at ? -1 : row < at ? row : row - 1));
		}
		case 'Clear':
			return replaceRows(form, c, [], () => -1);
	}
	throw new VbaHostError(438);
}

export function attachControls(
	objects: VbaHostObjects,
	controls: Control[],
	notify: () => void,
	owner: () => VbaWireObject,
	focus: (control: Control) => void,
	drags: Drags,
) {
	const data = new Map(controls.map((c) => [c.name.toLowerCase(), c]));
	const control = (name: string) => {
		const item = data.get(name.toLowerCase());
		if (!item) throw new VbaHostError(438);
		return item;
	};
	const raise = (events: readonly CodeEvent[]) => {
		for (const [source, type] of events) objects.notifyControl(owner(), source.name, type);
		notify();
	};
	const refs = new Map<Control, VbaWireObject>();
	for (const c of controls) {
		refs.set(
			c,
			objects.add(c.kind satisfies VbaUserFormControlKind, {
				get: (member, args) =>
					member === 'Name' ? officeText(c.name) : readMember(c, member, args),
				let: (member, args, value) => {
					const before = c.value;
					const events = assignMember(controls, c, member, args, value);
					// Code that moves, hides or disables a scroll bar ends the user's drag.
					if (c.value !== before || !c.enabled || !c.visible) drags.delete(c);
					raise(events);
				},
				call(member, args) {
					if (member === 'SetFocus') focus(c);
					else raise(callMember(controls, c, member, args));
					return undefined;
				},
			}),
		);
	}
	const item = (index?: VbaWireValue) => {
		const c =
			index?.t === 'string' ? data.get(index.v.toLowerCase()) : controls[officeIndex(index)];
		if (!c) throw new VbaHostError(9);
		return refs.get(c)!;
	};
	const collection = objects.add('Controls', {
		get: (member, [index]) => (member === 'Count' ? officeLong(controls.length) : item(index)),
		enumerate: () => [...refs.values()],
	});
	return {
		control,
		get: (name: string) => refs.get(control(name))!,
		collection: (index?: VbaWireValue) =>
			!index || index.t === 'missing' ? collection : item(index),
	};
}
