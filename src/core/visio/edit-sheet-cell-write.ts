import { assertPartsFollow } from './edit-instance-checks';
import { localScope, type InstanceScope } from './edit-instance-scope';
import { effectiveFormula, effectiveNode, type InstanceCell } from './edit-instance-sheet';
import { cellUnit } from './edit-recalculate-types';
import type { VisioSheetCellEdit } from './edit-sheet-cell';
import { commitPlainSheetCell, plainSheetCell } from './edit-sheet-cell-text';
import { commitSheetCells, readScopeCell, sheetScope } from './edit-sheet-cells';
import type { MasterTemplate } from './edit-text-instance';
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
import { fail, VisioPackageError } from './package-common';
import { attribute, children } from './sheet';

/** Cells that hold text, links or commands, less those `edit-sheet-cell-text.ts` writes. */
const TEXT_CELLS =
	/^(prompt|label|format|menu|sortkey|description|address|subaddress|extrainfo|frame|comment|name|nameuniv|buttonface|action|tagname|bulletstr|bulletfont|font|langid|relationships|layermember|thedata|thetext|eventdblclick|eventxfmod|eventdrop|eventmultidrop|begtrigger|endtrigger)$/i;
const PLACEMENT =
	/^(pin[xy]|locpin[xy]|width|height|angle|flip[xy]|begin[xy]|end[xy]|geometry\d+\..+)$/;
/** Sections whose cells may hold a number of any kind. */
const FREE = new Set(['User', 'Scratch']);
const MAX_VISITED = 20_000;

const mentioned = (source: string): { cell: string; shapeId?: string }[] =>
	[...source.matchAll(/(?:\bSheet\.(\d+)!)?([A-Za-z_][A-Za-z_0-9.]*)/g)].map((match) => ({
		cell: match[2]!,
		...(match[1] === undefined ? {} : { shapeId: match[1] }),
	}));

/** Whether `from` already follows `target`, so a formula in `target` that reads it would be a loop. */
function follows(scope: InstanceScope, from: InstanceCell[], target: InstanceCell): boolean {
	const seen = new Set(from);
	for (const cell of seen) {
		if (cell === target) return true;
		if (seen.size > MAX_VISITED)
			fail('LIMIT_FORMULA_STEPS', 'ShapeSheet dependency evaluation limit exceeded.');
		const source = effectiveFormula(cell);
		if (!source) continue;
		const own = attribute(cell.local, 'F');
		const local = own !== undefined && own !== 'Inh';
		for (const reference of mentioned(source)) {
			const read = scope.resolve(cell, reference.cell, reference.shapeId, local);
			if (read) seen.add(read);
		}
	}
	return false;
}

function expected(cell: InstanceCell): VisioFormulaUnit | undefined {
	const unit = attribute(cell.local, 'U') ?? attribute(cell.inherited, 'U');
	if (unit !== undefined) {
		try {
			return visioFormulaCachedValue('0', unit).unit;
		} catch {
			fail('UNSUPPORTED_SHEET_CELL', 'This cell holds text or a date, which cannot be typed here.');
		}
	}
	const section = cell.section?.name ?? '';
	if (FREE.has(section)) return undefined;
	if (['Control', 'Connection'].includes(section) && /^(X|Y|XDyn|YDyn)$/.test(cell.name))
		return 'length';
	return cellUnit(cell.names[0]!, cell.relative);
}

const isConstant = (ast: VisioFormulaAst): boolean =>
	ast.kind === 'number' ||
	(ast.kind === 'unary' && isConstant(ast.operand)) ||
	(ast.kind === 'reference' &&
		ast.reference.shapeId === undefined &&
		/^(true|false)$/i.test(ast.reference.cell));

function assertEditable(
	scope: InstanceScope,
	root: Element,
	cell: InstanceCell,
	whole: boolean,
): void {
	const name = cell.names[0]!;
	const saved = attribute(effectiveNode(cell), 'V') ?? '';
	if (
		TEXT_CELLS.test(cell.name) ||
		['Field', 'Hyperlink'].includes(cell.section?.name ?? '') ||
		(cell.section?.name === 'Property' && !['Invisible', 'Verify'].includes(cell.name)) ||
		(saved.trim() && !Number.isFinite(Number(saved)) && !/^(#|Themed$)/i.test(saved)) ||
		/\b(NURBS|POLYLINE)\s*\(/i.test(`${saved} ${effectiveFormula(cell) ?? ''}`)
	)
		fail('UNSUPPORTED_SHEET_CELL', 'Text, data and command cells cannot be changed here.');
	const sheet = scope.root;
	if (!PLACEMENT.test(name)) return;
	const id = attribute(sheet.instance, 'ID');
	const objType = sheet.byName.get('objtype');
	const glued = children(root, 'Connects').some((list) =>
		children(list, 'Connect').some((item) => attribute(item, 'FromSheet') === id),
	);
	if (glued || Number(attribute(objType && effectiveNode(objType), 'V')) === 2)
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'A connector is routed from its ends: move them on the drawing.',
		);
	if (sheet.byName.has('user.msvstructuretype'))
		fail(
			'EDIT_UNSUPPORTED_DEPENDENCY',
			'Containers, lists and callouts are moved and sized on the drawing.',
		);
	if (name !== 'width' && name !== 'height') return;
	const local = !sheet.instance.hasAttribute('Master');
	try {
		if (!whole) fail('UNSUPPORTED_INSTANCE_EDIT', 'The group holds stencil shapes.');
		assertPartsFollow(scope);
	} catch (error) {
		if (!local || !(error instanceof VisioPackageError)) throw error;
		fail(
			'UNSUPPORTED_INSTANCE_EDIT',
			'The shapes in this group keep their own size: resize the group on the drawing.',
		);
	}
}

/**
 * Type a value or a formula into a ShapeSheet cell. Text goes in quotes and a colour is
 * `RGB(r,g,b)` (`edit-sheet-cell-text.ts`). A formula reads cells of the same shape;
 * whatever follows the cell is recalculated by the same writer that moves a control handle. A
 * guarded cell, one another sheet reads, a formula this editor cannot evaluate and one that would
 * read itself are refused with the reason, and nothing is written.
 */
export async function applySheetCellEdit(
	roots: ReadonlyMap<string, Element>,
	edit: VisioSheetCellEdit,
	template: MasterTemplate,
	check: () => void,
): Promise<readonly string[]> {
	const root = roots.get(edit.pageId);
	if (!root) fail('EDIT_TARGET_NOT_FOUND', 'Page does not exist.');
	let whole = true;
	const scope = await sheetScope(root, edit.shapeId, template, (shape) => {
		const local = localScope(shape, check);
		whole = local.whole;
		return local;
	});
	check();
	const cell =
		scope.root.byName.get(edit.cell.toLowerCase()) ??
		fail('EDIT_TARGET_NOT_FOUND', 'The shape has no such ShapeSheet cell.');
	if (/^(user|prop)\.msv/.test(cell.names[0]!))
		fail('EDIT_PROTECTED_CELL', 'This cell tells Visio what the shape is and cannot be changed.');
	const plain = plainSheetCell(scope, cell, edit.formula);
	if (plain) return commitPlainSheetCell(roots, edit.pageId, scope, cell, plain, check);
	assertEditable(scope, root, cell, whole);
	const unit = expected(cell);

	let ast: VisioFormulaAst;
	let analysis: ReturnType<typeof analyzeVisioFormula>;
	try {
		ast = parseVisioFormula(edit.formula);
		analysis = analyzeVisioFormula(ast);
	} catch {
		return fail('INVALID_FORMULA', 'The formula is not valid.');
	}
	if (analysis.dynamic)
		fail('UNSUPPORTED_FORMULA', 'The formula uses a function this editor cannot calculate.');
	const inputs: InstanceCell[] = [];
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
		const input = scope.resolve(cell, reference.cell, undefined, true);
		if (input) inputs.push(input);
	}
	if (follows(scope, inputs, cell)) fail('INVALID_FORMULA', 'The formula would read its own cell.');
	let result: VisioFormulaValue;
	try {
		result = evaluateVisioFormula(ast, read);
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
	const typed = constant ? /([a-z]+)\s*$/i.exec(edit.formula)?.[1] : undefined;
	const size = typed === undefined ? undefined : visioUnitSize(typed);
	return commitSheetCells(
		roots,
		edit.pageId,
		edit.shapeId,
		scope,
		[
			{
				cell,
				value: result.value,
				...(constant ? {} : { formula: edit.formula }),
				...(size ? { unit: size.name === 'inch' ? 'IN' : size.name.toUpperCase() } : {}),
			},
		],
		check,
	);
}
