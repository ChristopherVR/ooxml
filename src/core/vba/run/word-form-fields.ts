// ActiveDocument.FormFields: the legacy form fields (text, check box, drop-down) of the main story.
import { VbaHostError, type VbaHostObjects } from './host-objects';
import {
	officeCollection,
	officeCollectionClass,
	officeGetters,
	officeIndex,
	officeIndexedProperty,
	officeItem,
	officeLong,
	officeReadClass,
	officeText,
} from './office';
import type { VbaWireObject, VbaWireValue } from './wire';
import type {
	Span,
	WordFormField,
	WordFormFieldChange,
	WordStory,
	WordStoryPort,
} from './word-story';

/** `WdFieldType` of the three legacy form fields. */
export const formFieldConstants = {
	wdFieldFormTextInput: 70,
	wdFieldFormCheckBox: 71,
	wdFieldFormDropDown: 83,
};

const TYPES = {
	text: formFieldConstants.wdFieldFormTextInput,
	checkbox: formFieldConstants.wdFieldFormCheckBox,
	dropDown: formFieldConstants.wdFieldFormDropDown,
} as const;

const flag = (v: boolean): VbaWireValue => ({ t: 'boolean', v });

function resultText(value: VbaWireValue): string {
	if (value.t === 'string') return value.v;
	switch (value.t) {
		case 'byte':
		case 'integer':
		case 'long':
		case 'single':
		case 'double':
			return String(value.v);
	}
	throw new VbaHostError(13);
}

export function wordFormFields(
	objects: VbaHostObjects,
	input: WordStoryPort,
	story: WordStory,
	range: (start: number, end: number) => VbaWireObject,
) {
	officeCollectionClass(objects, 'FormFields');
	objects.defineClass({
		name: 'FormField',
		members: [
			...['Name', 'Type', 'Enabled', 'Range', 'CheckBox', 'DropDown'].map((name) => ({
				name,
				get: true,
			})),
			{ name: 'Result', get: true, let: true },
		],
	});
	const state = [
		{ name: 'Valid', get: true },
		{ name: 'Value', get: true, let: true },
	];
	objects.defineClass({ name: 'CheckBox', members: state });
	objects.defineClass({
		name: 'DropDown',
		members: [...state, officeIndexedProperty('ListEntries')],
	});
	officeCollectionClass(objects, 'ListEntries');
	officeReadClass(objects, 'ListEntry', ['Name', 'Index']);

	const all = (): readonly WordFormField[] => input.formFields!();
	const wrap = (item: WordFormField): VbaWireObject => {
		const live = story.track(item.start, item.end);
		// Names repeat, so a field is known by where it is.
		const current = (): WordFormField => {
			const { start } = live.read();
			const found = all().find((field) => field.start === start && field.kind === item.kind);
			if (!found) throw new VbaHostError(5825);
			return found;
		};
		const set = (change: WordFormFieldChange) => {
			if (!input.setFormField) throw new VbaHostError(70);
			const field = current();
			story.editWithin(field, () => input.setFormField!(field, change));
		};
		const entry = (field: WordFormField, index: number) => {
			if (index < 0 || index >= (field.entries?.length ?? 0)) throw new VbaHostError(5941);
			set({ selected: index });
		};
		/** The field as `kind`, or the refusal of a part that only that kind has. */
		const as = (kind: WordFormField['kind']) => {
			const field = current();
			if (field.kind !== kind) throw new VbaHostError(4605, 'The form field is of another type.');
			return field;
		};
		const checkBox = () =>
			objects.add('CheckBox', {
				get: officeGetters({
					Valid: () => flag(current().kind === 'checkbox'),
					Value: () => flag(as('checkbox').checked === true),
				}),
				let: (_member, _args, value) => {
					as('checkbox');
					set({ checked: value.t === 'boolean' ? value.v : officeIndex(value) !== 0 });
				},
			});
		const entries = () => (as('dropDown').entries ?? []).map((name, index) => ({ name, index }));
		const listEntry = ({ name, index }: { name: string; index: number }) =>
			objects.add('ListEntry', {
				get: officeGetters({
					Name: () => officeText(name),
					Index: () => officeLong(index + 1),
				}),
			});
		const dropDown = () =>
			objects.add('DropDown', {
				get: officeGetters({
					Valid: () => flag(current().kind === 'dropDown'),
					Value: () => officeLong((as('dropDown').selected ?? -1) + 1),
					ListEntries: ([index]) =>
						index && index.t !== 'missing'
							? officeItem(entries(), index, listEntry, 5941)
							: officeCollection(objects, 'ListEntries', entries, listEntry, { error: 5941 }),
				}),
				let: (_member, _args, value) => entry(as('dropDown'), officeIndex(value) - 1),
			});
		return objects.add('FormField', {
			get: officeGetters({
				Name: () => officeText(current().name),
				Type: () => officeLong(TYPES[item.kind]),
				Enabled: () => flag(current().enabled),
				Result: () => officeText(current().result),
				Range: () => {
					const { start, end }: Span = current();
					return range(start, end);
				},
				CheckBox: checkBox,
				DropDown: dropDown,
			}),
			let: (_member, _args, value) => {
				const field = current();
				const text = resultText(value);
				if (field.kind === 'text') set({ result: text });
				else if (field.kind === 'dropDown') entry(field, field.entries?.indexOf(text) ?? -1);
				else throw new VbaHostError(4605, 'Set the CheckBox.Value of a check box form field.');
			},
		});
	};
	return ([index]: readonly VbaWireValue[]): VbaWireObject =>
		index && index.t !== 'missing'
			? officeItem(all(), index, wrap, 5941)
			: officeCollection(objects, 'FormFields', all, wrap, { error: 5941 });
}
