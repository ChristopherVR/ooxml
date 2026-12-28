import { executableCellFormula } from './cell-formula';
import { redirectCalls, replaceFirstArgument } from './edit-formula-text';
import {
	evaluateVisioFormula,
	parseVisioFormula,
	visioFormulaCachedValue,
	VisioFormulaError,
	type VisioFormulaAst,
} from './formula';
import { fail } from './package-common';
import { attribute, children } from './sheet';

// How a format or page setting takes a new value into its formula: `BOUND` as its first argument,
// `SETATREF` in the User, Shape Data or Scratch cell it names. Recorded from Visio 16 for
// SetFormulas, CharProps, ParaProps, Bold and the page size in
// `__fixtures__/replaced-format-formulas-native.json`.

/** A new value as its cell stores it. A color is stored as `#rrggbb` with its `RGB(...)` formula. */
export interface VisioSetting {
	readonly value: string;
	readonly unit?: string | undefined;
	readonly formula?: string | undefined;
}
export interface VisioSettingWrite {
	/** The name other formulas use for the cell. */
	readonly name: string;
	readonly node: Element;
	readonly values: Readonly<Record<'V' | 'F' | 'U', string | null>>;
}
const MAX_REDIRECTS = 8;
const refuse = (why: string): never =>
	fail('EDIT_PROTECTED_CELL', `The formula of this setting ${why}, so it cannot be changed here.`);
const literalUnit: Readonly<Record<string, string>> = { length: 'IN', angle: 'RAD' };

/** The value cell of `sheet` that a reference such as `User.Tint` or `User.Tint.Value` names. */
function valueCell(sheet: Element, name: string): Element | undefined {
	const [section, row, column = 'Value'] = name.split('.');
	const same = (node: Element, wanted: string | undefined) =>
		attribute(node, 'N')?.toLowerCase() === wanted?.toLowerCase();
	const wanted = { user: 'User', prop: 'Property' }[section!.toLowerCase()];
	if (!wanted || !row) return;
	const rows = children(sheet, 'Section')
		.filter((node) => same(node, wanted))
		.flatMap((node) => children(node, 'Row'));
	const found = rows.find((node) => same(node, row));
	return children(found, 'Cell').find((node) => same(node, column));
}

/**
 * The writes that put `setting` into the formula of `cell`, the cell itself first, or undefined
 * when the formula gives way to it (`replaceableCell` says whether it may).
 */
export function visioSettingWrites(
	sheet: Element,
	name: string,
	cell: Element | undefined,
	setting: VisioSetting,
	depth = 0,
): VisioSettingWrite[] | undefined {
	const source = executableCellFormula(attribute(cell, 'F'));
	if (!cell || !source || cell.hasAttribute('E') || !/\b(BOUND|SETATREF)\s*\(/i.test(source))
		return;
	const ast = parseVisioFormula(source, { qualified: true });
	if (ast.kind !== 'call') return;
	if (ast.name === 'BOUND') {
		const { formula } = setting;
		const { value, unit } = visioFormulaCachedValue(setting.value, setting.unit);
		if (
			formula ||
			!Number.isFinite(value) ||
			ast.args.slice(1).some((arg) => redirectCalls(arg).length)
		)
			return refuse('sets limits that do not suit the value');
		const literal: VisioFormulaAst = { kind: 'number', value, unit };
		try {
			const result = evaluateVisioFormula(
				{ ...ast, args: [literal, ...ast.args.slice(1)] },
				(reference) => {
					if (/^(true|false)$/i.test(reference.cell))
						return { value: Number(/^true$/i.test(reference.cell)), unit: 'scalar' };
					return refuse('sets limits that other cells compute');
				},
			);
			if (result.unit !== unit) return refuse('sets limits in another unit');
			const text = `${value}${literalUnit[unit as string] ?? ''}`.toUpperCase();
			return [
				{
					name,
					node: cell,
					values: {
						V: result.value === value ? setting.value : String(result.value),
						F: replaceFirstArgument(source, 'BOUND', text, true),
						U: attribute(cell, 'U') ?? setting.unit ?? null,
					},
				},
			];
		} catch (error) {
			if (!(error instanceof VisioFormulaError)) throw error;
			return refuse('sets limits that cannot be computed');
		}
	}
	if (ast.name !== 'SETATREF') return;
	const target = ast.args.length === 1 ? ast.args[0] : undefined;
	const { reference } = target?.kind === 'reference' ? target : {};
	const node =
		reference && reference.shapeId === undefined && !reference.sheet && reference.page === undefined
			? valueCell(sheet, reference.cell)
			: undefined;
	if (!reference || !node || node.hasAttribute('E') || attribute(node, 'U') === 'STR')
		return refuse('passes its value on to a cell that cannot be written');
	if (depth >= MAX_REDIRECTS) return refuse('passes its value on in a circle');
	const old = executableCellFormula(attribute(node, 'F'));
	if (attribute(node, 'F') === 'Inh' || (old && /^\s*GUARD\s*\(/i.test(old)))
		return refuse('passes its value on to a protected cell');
	// Only a plain color was recorded: a theme color or a picture stays refused.
	if (setting.formula && !/^RGB\(\d+,\d+,\d+\)$/.test(setting.formula))
		return refuse('passes a plain value on');
	const passed = visioSettingWrites(sheet, reference.cell, node, setting, depth + 1) ?? [
		{
			name: reference.cell,
			node,
			values: {
				V: setting.value,
				F: setting.formula ?? null,
				U: setting.formula ? 'COLOR' : (setting.unit ?? null),
			},
		},
	];
	return [
		{
			name,
			node: cell,
			values: { V: passed[0]!.values.V, F: attribute(cell, 'F')!, U: attribute(cell, 'U') ?? null },
		},
		...passed,
	];
}

/**
 * The writes of several settings of one sheet, in the order they are made. Two that go to the same
 * cell leave the later value in it, and every setting that takes its value from that cell shows it,
 * as in Visio 16 (`__fixtures__/shared-targets-native.json`).
 */
export function settleSettingWrites(
	plans: readonly (readonly VisioSettingWrite[])[],
): VisioSettingWrite[][] {
	const final = new Map(plans.map((plan) => [plan.at(-1)!.node, plan.at(-1)!]));
	return plans.map((plan) => {
		const last = final.get(plan.at(-1)!.node)!;
		if (last.values.U !== plan.at(-1)!.values.U)
			return refuse(
				'passes its value on to a cell that another setting gives another kind of value',
			);
		return [
			...plan.slice(0, -1).map((write) => ({
				...write,
				values: { ...write.values, V: last.values.V },
			})),
			last,
		];
	});
}

export function applySettingWrites(writes: readonly VisioSettingWrite[]): void {
	for (const { node, values } of writes)
		for (const [name, value] of Object.entries(values))
			if (value === null) node.removeAttribute(name);
			else node.setAttribute(name, value);
}
