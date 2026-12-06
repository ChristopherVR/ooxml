import {
	calculatedItemReference,
	pivotColumnFields,
	pivotPageItemLabel,
	pivotPageItems,
	pivotRowFields,
	type PivotCalculatedItem,
} from 'ooxml-core/xlsx';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { selectedPivot } from '../commands/pivots';
import { assertPivotEditingAvailable } from '../commands/pivot-availability';
import { el, field, select, text, textInput } from './fields';
import { button, showDialog } from './frame';

/**
 * Insert Calculated Item (PivotTable Analyze > Fields, Items & Sets > Calculated Item): a named
 * item of a row or column field computed from the field's other items. The calculated items of
 * a report all belong to one field, so once there are some the dialog edits that field's.
 */
export async function openCalculatedItem(ctx: EditorContext): Promise<void> {
	const selected = selectedPivot(ctx);
	if (!selected) return;
	const { t, pivot } = selected;
	const existing: PivotCalculatedItem[] = pivot.calculatedItems ?? [];
	const axes = [...pivotRowFields(pivot), ...pivotColumnFields(pivot)];
	const choices = existing.length ? [existing[0]!.field] : axes;
	const fields = select(
		ctx,
		choices.map((name) => [name, name]),
		choices[0],
		true,
	);
	const name = textInput(ctx, existing[0]?.name ?? '');
	name.maxLength = 255;
	const names = el(ctx, 'datalist');
	names.id = `xve-calc-items-${Math.random().toString(36).slice(2)}`;
	for (const entry of existing) {
		const option = el(ctx, 'option');
		option.value = entry.name;
		names.append(option);
	}
	name.setAttribute('list', names.id);
	const formula = textInput(ctx, existing[0] ? `=${existing[0].formula}` : '=');
	formula.maxLength = 8192;
	const items = select(ctx, [], undefined, true);
	const fillItems = () => {
		items.replaceChildren();
		for (const item of pivotPageItems(pivot, fields.value)) {
			const option = el(ctx, 'option');
			option.value = option.textContent = String(pivotPageItemLabel(item));
			items.append(option);
		}
	};
	fillItems();
	fields.addEventListener('change', fillItems);
	const insert = button(ctx, 'Insert Item');
	insert.addEventListener('click', () => {
		if (!items.value) return;
		const at = formula.selectionStart ?? formula.value.length;
		const end = formula.selectionEnd ?? at;
		formula.setRangeText(calculatedItemReference(fields.value, items.value), at, end, 'end');
		formula.focus();
	});
	// Naming an existing item shows its formula as soon as the name matches.
	name.addEventListener('input', () => {
		const match = existing.find((entry) => entry.name === name.value.trim());
		if (match) formula.value = `=${match.formula}`;
	});
	await showDialog(ctx, {
		name: 'pivot-calculated-item',
		heading: 'Insert Calculated Item',
		body: [
			names,
			field(ctx, 'Field:', fields),
			field(ctx, 'Name:', name),
			field(ctx, 'Formula:', formula),
			field(ctx, 'Items:', items),
			insert,
			text(ctx, 'Clear the formula to delete the calculated item.'),
		],
		opened: () => name.focus(),
		submit: () => {
			assertPivotEditingAvailable(ctx);
			const label = name.value.trim();
			const body = formula.value.trim().replace(/^=/, '').trim();
			const known = existing.some((entry) => entry.name === label);
			if (!label || !fields.value || (!body && !known))
				throw new Error('Enter a unique item name and a formula over the items of its field.');
			const entry = { field: fields.value, name: label, formula: body };
			const calculatedItems = body
				? known
					? existing.map((item) => (item.name === label ? entry : item))
					: [...existing, entry]
				: existing.filter((item) => item.name !== label);
			t.session.updatePivotTable(t.sheet, pivot.name, { calculatedItems });
			return true;
		},
	});
}
