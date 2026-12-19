// Go To (names and references) and Go To Special (cells of a kind).
import {
	quoteSheetName,
	sheetByName,
	type CellAddress,
	type CellRange,
	type DefinedName,
} from 'ooxml-core/xlsx';
import {
	findDefinedName,
	parseSheetReference,
	type SpecialKind,
	selectSpecial,
} from 'ooxml-core/xlsx/ui';
import type { EditorContext } from 'ooxml-core/xlsx/ui';
import { checkbox, field, invalid, listBox, radios, text, textInput } from './fields';
import { button, showDialog } from './frame';

/** Selects a range on a sheet, switching sheets when needed. */
export function selectOn(ctx: EditorContext, sheet: number, range: CellRange): void {
	if (sheet !== ctx.activeSheet()) ctx.setActiveSheet(sheet);
	ctx.selection.set({ sheet, ranges: [range], anchor: range.start, active: range.start });
	ctx.grid()?.scrollTo(range.start);
}

/** Resolves `A1`, `A1:B2`, `Sheet!A1`, `'My Sheet'!$A$1` or a defined name to a sheet and range. */
export function resolveReference(
	ctx: EditorContext,
	input: string,
	depth = 0,
	r1c1Base?: CellAddress,
	sheet = ctx.activeSheet(),
): { sheet: number; range: CellRange } | undefined {
	const workbook = ctx.workbook();
	if (!workbook || depth > 4) return undefined;
	const ref = input.trim().replace(/^=/, '');
	if (!ref) return undefined;
	const target = parseSheetReference(workbook, sheet, ref, r1c1Base);
	if (target) return target;
	const bang = ref.lastIndexOf('!');
	if (bang >= 0) {
		const prefix = ref.slice(0, bang);
		const owner = sheetByName(
			workbook,
			prefix.startsWith("'") && prefix.endsWith("'")
				? prefix.slice(1, -1).replace(/''/g, "'")
				: prefix,
		);
		if (!owner) return undefined;
		sheet = workbook.sheets.indexOf(owner);
	}
	const named = findDefinedName(workbook, sheet, ref.slice(bang + 1));
	if (!named || (bang >= 0 && named.localSheet !== sheet)) return undefined;
	return resolveReference(ctx, named.formula, depth + 1, undefined, named.localSheet ?? sheet);
}

export function openGoTo(ctx: EditorContext): Promise<string | undefined> {
	const workbook = ctx.workbook();
	const reference = textInput(ctx);
	let confirm: (() => void) | undefined;
	const choices = new Map<string, DefinedName>();
	for (const named of workbook?.definedNames ?? []) {
		if (named.hidden || named.name.startsWith('_xlnm.')) continue;
		const owner = named.localSheet === undefined ? undefined : workbook?.sheets[named.localSheet];
		if (named.localSheet !== undefined && !owner) continue;
		choices.set(owner ? `${quoteSheetName(owner.name)}!${named.name}` : named.name, named);
	}
	let picked: DefinedName | undefined;
	reference.addEventListener('input', () => {
		picked = undefined;
	});
	const list = listBox(
		ctx,
		'Go to:',
		(name) => {
			reference.value = name;
			picked = choices.get(name);
		},
		() => confirm?.(),
	);
	list.setItems([...choices.keys()].map((name) => [name, name] as const));
	const special = button(ctx, 'Special...');
	return showDialog<string>(
		ctx,
		{
			name: 'go-to',
			heading: 'Go To',
			body: [
				text(ctx, 'Go to:', 'xve-field-label'),
				list.element,
				field(ctx, 'Reference:', reference),
			],
			buttons: [special],
			opened: () => reference.focus(),
			submit: () => {
				const base = workbook?.refMode === 'R1C1' ? ctx.selection.get().active : undefined;
				// An explicitly picked workbook name remains distinct from a same-named local one.
				// Do not navigate an ambiguous same-scope name from a malformed workbook.
				if (
					picked &&
					workbook &&
					findDefinedName(workbook, picked.localSheet ?? -1, picked.name) !== picked
				) {
					return invalid(ctx, reference, 'Reference is not valid.');
				}
				const target = picked
					? resolveReference(
							ctx,
							picked.formula,
							1,
							undefined,
							picked.localSheet ?? ctx.activeSheet(),
						)
					: resolveReference(ctx, reference.value, 0, base);
				if (!target) return invalid(ctx, reference, 'Reference is not valid.');
				selectOn(ctx, target.sheet, target.range);
				return reference.value.trim();
			},
		},
		(open) => {
			confirm = () => open.element.querySelector<HTMLButtonElement>('.xve-btn-primary')?.click();
			special.addEventListener('click', () => {
				open.close();
				void ctx.dialogs.open('go-to-special');
			});
		},
	);
}

const SPECIAL: ReadonlyArray<readonly [SpecialKind, string]> = [
	['comments', 'Notes'],
	['constants', 'Constants'],
	['formulas', 'Formulas'],
	['blanks', 'Blanks'],
	['currentRegion', 'Current region'],
	['lastCell', 'Last cell'],
	['conditional', 'Conditional formats'],
	['validation', 'Data validation'],
];

const TYPES = [
	['numbers', 'Numbers'],
	['text', 'Text'],
	['logicals', 'Logicals'],
	['errors', 'Errors'],
] as const;

export function openGoToSpecial(ctx: EditorContext): Promise<SpecialKind | undefined> {
	const choice = radios(ctx, 'Select', SPECIAL, 'comments');
	const types = TYPES.map(([value, label]) => ({ value, ...checkbox(ctx, label, true) }));
	const typeBox = ctx.host.ownerDocument.createElement('div');
	typeBox.className = 'xve-row';
	typeBox.append(...types.map((t) => t.wrapper));
	const sync = (): void => {
		const kind = choice.get();
		for (const t of types) t.input.disabled = kind !== 'formulas' && kind !== 'constants';
	};
	for (const input of choice.inputs) input.addEventListener('change', sync);
	sync();
	return showDialog<SpecialKind>(ctx, {
		name: 'go-to-special',
		heading: 'Go To Special',
		body: [choice.element, typeBox],
		opened: () => choice.inputs[0]?.focus(),
		submit: () => {
			const kind = choice.get() as SpecialKind;
			const chosen = types.filter((t) => t.input.checked).map((t) => t.value);
			const query =
				kind === 'formulas' || kind === 'constants' ? { kind, types: chosen } : { kind };
			if (!selectSpecial(ctx, query)) {
				ctx.toast(ctx.t('No cells were found.'), 'info');
				return undefined;
			}
			return kind;
		},
	});
}
