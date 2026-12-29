import type { InstanceScope } from './edit-instance-scope';
import { effectiveFormula, effectiveNode, type InstanceCell } from './edit-instance-sheet';
import { sheetCellText } from './edit-sheet-cell-formula';
import { assertNoLoop } from './edit-sheet-cell-loop';
import { cellUnit } from './edit-recalculate-types';
import { readScopeCell, type SheetCellWrite } from './edit-sheet-cells';
import {
	analyzeVisioFormula,
	evaluateVisioFormula,
	parseVisioFormula,
	visioFormulaCachedValue,
	visioUnitSize,
	type VisioFormulaAst,
	type VisioFormulaUnit,
	type VisioFormulaValue,
} from './formula';
import { hasHiddenUnit, hasPercent } from './formula-number-text';
import { isBooleanFormula } from './formula-text-functions';
import { fail } from './package-common';
import { attribute } from './sheet';

/** Cells that hold text, links or commands, less those `edit-sheet-cell-text.ts` writes. */
const TEXT_CELLS =
	/^(prompt|label|format|menu|sortkey|description|address|subaddress|extrainfo|frame|comment|name|nameuniv|buttonface|action|tagname|bulletstr|bulletfont|font|langid|relationships|layermember|thedata|thetext|eventdblclick|eventxfmod|eventdrop|eventmultidrop|begtrigger|endtrigger)$/i;

/** Refuse a cell whose content is not a number. */
export function assertNumberCell(cell: InstanceCell): void {
	const saved = attribute(effectiveNode(cell), 'V') ?? '';
	if (
		TEXT_CELLS.test(cell.name) ||
		cell.section?.name === 'Field' ||
		(cell.section?.name === 'Property' && !['Invisible', 'Verify'].includes(cell.name)) ||
		(saved.trim() && !Number.isFinite(Number(saved)) && !/^(#|Themed$)/i.test(saved)) ||
		/\b(NURBS|POLYLINE)\s*\(/i.test(`${saved} ${effectiveFormula(cell) ?? ''}`)
	)
		fail('UNSUPPORTED_SHEET_CELL', 'Text, data and command cells cannot be changed here.');
}

/** Sections whose cells may hold a number of any kind. */
const FREE = new Set(['User', 'Scratch']);

function expected(cell: InstanceCell): VisioFormulaUnit | undefined {
	const unit = attribute(cell.local, 'U') ?? attribute(cell.inherited, 'U');
	const free = FREE.has(cell.section?.name ?? '');
	if (unit !== undefined) {
		// Such a cell takes the unit of what is typed.
		if (free && unit === 'PER') return undefined;
		try {
			const saved = visioFormulaCachedValue('0', unit).unit;
			return cell.section?.name === 'User' && !/^(STR|DATE)$/i.test(unit) ? undefined : saved;
		} catch {
			fail('UNSUPPORTED_SHEET_CELL', 'This cell holds text or a date, which cannot be typed here.');
		}
	}
	const section = cell.section?.name ?? '';
	if (free) return undefined;
	if (['Control', 'Connection'].includes(section) && /^(X|Y|XDyn|YDyn)$/.test(cell.name))
		return 'length';
	return cellUnit(cell.names[0]!, cell.relative);
}

/**
 * The unit Visio saves with a cell that takes any number (`sheet-values-native.md`). What joins the
 * cell to a text goes by it: `TRUE`, `100%`, `5"`.
 */
function freeUnit(
	ast: VisioFormulaAst,
	unit: VisioFormulaUnit,
	constant: boolean,
): string | undefined {
	if (!constant && isBooleanFormula(ast)) return 'BOOL';
	if (hasPercent(ast)) return 'PER';
	return unit === 'length' ? 'DL' : unit === 'angle' ? 'DA' : undefined;
}

const isConstant = (ast: VisioFormulaAst): boolean =>
	ast.kind === 'number' ||
	(ast.kind === 'unary' && isConstant(ast.operand)) ||
	(ast.kind === 'reference' &&
		ast.reference.shapeId === undefined &&
		/^(true|false)$/i.test(ast.reference.cell));

/**
 * What typing `source` into a cell that holds a number stores: the value with the unit it was given
 * in, and the formula unless it is a constant. A formula reads cells of the same sheet.
 */
export function numericSheetCell(
	scope: InstanceScope,
	cell: InstanceCell,
	source: string,
	options: {
		/** Take a value only. */
		constant?: boolean;
		/** The kind of number a cell saved without a unit holds. */
		unit?: VisioFormulaUnit;
	} = {},
): SheetCellWrite {
	const saved = expected(cell);
	const unit = saved === 'scalar' ? (options.unit ?? saved) : saved;

	let ast: VisioFormulaAst;
	let analysis: ReturnType<typeof analyzeVisioFormula>;
	try {
		ast = parseVisioFormula(source);
		analysis = analyzeVisioFormula(ast);
	} catch {
		return fail('INVALID_FORMULA', 'The formula is not valid.');
	}
	if (options.constant && !isConstant(ast))
		fail('UNSUPPORTED_FORMULA', 'Type a value: only a value can be stored in this cell here.');
	if (analysis.dynamic)
		fail('UNSUPPORTED_FORMULA', 'The formula uses a function this editor cannot calculate.');
	const read = (reference: { cell: string; shapeId?: string }): VisioFormulaValue => {
		if (reference.shapeId !== undefined)
			fail('UNSUPPORTED_FORMULA', 'The formula may only read cells of the same shape.');
		return (
			readScopeCell(scope, cell, reference, true) ??
			fail('UNSUPPORTED_FORMULA', `The shape has no number in ${reference.cell}.`)
		);
	};
	for (const reference of analysis.references) {
		if (reference.shapeId !== undefined)
			fail('UNSUPPORTED_FORMULA', 'The formula may only read cells of the same shape.');
	}
	assertNoLoop(scope, cell, source);
	let result: VisioFormulaValue;
	try {
		result = evaluateVisioFormula(ast, read, {
			cellText: (reference) => sheetCellText(scope, cell, reference),
		});
	} catch (error) {
		if (error instanceof Error && error.name === 'VisioFormulaError')
			fail('UNSUPPORTED_FORMULA', 'The formula cannot be calculated here.');
		throw error;
	}
	if (unit && result.unit !== unit) {
		if (result.unit !== 'scalar' || result.value !== 0)
			fail(
				'INVALID_FORMULA',
				unit === 'length'
					? 'Give the length a unit, such as 2 in or 50 mm.'
					: unit === 'angle'
						? 'Give the angle a unit, such as 45 deg.'
						: 'This cell does not take a value with that unit.',
			);
	}
	if (!Number.isFinite(result.value) || Math.abs(result.value) > 1e6)
		fail('INVALID_FORMULA', 'The value is out of range.');
	if (
		(cell.names[0] === 'width' || cell.names[0] === 'height') &&
		!(result.value > 0) &&
		!scope.root.byName.has('beginx')
	)
		fail('INVALID_FORMULA', 'The size must be greater than zero.');
	const constant = isConstant(ast);
	const typed = constant ? /([a-z]+)\s*$/i.exec(source)?.[1] : undefined;
	const size = typed === undefined ? undefined : visioUnitSize(typed);
	const own = size
		? size.name === 'inch'
			? 'IN'
			: size.name.toUpperCase()
		: FREE.has(cell.section?.name ?? '')
			? freeUnit(ast, result.unit, constant)
			: undefined;
	return {
		cell,
		value: result.value,
		...(constant ? {} : { formula: source }),
		...(own || cell.section?.name === 'User' ? { unit: own } : {}),
		...(!own && (result.unit === 'area' || hasHiddenUnit(ast)) ? { hidden: true } : {}),
	};
}
