import { executableCellFormula } from './cell-formula';
import type { FormattingInstance } from './edit-instance-format';
import { isThemeLookupFormula } from './edit-formatting-cell-admission';
import { canonicalCell, namesCell } from './edit-formatting-lookups';
import { masterCells, masterShapes } from './edit-master-index';
import { VisioPackageError } from './package-common';
import { analyzeVisioFormula } from './formula-analyze';
import {
	evaluateVisioFormula,
	parseVisioFormula,
	visioFormulaCachedValue,
	type VisioFormulaAst,
	type VisioFormulaReference,
} from './formula';
import { attribute } from './sheet';

/** An edit that would leave an inherited value of another part out of date, whichever part it is. */
export class StalePartError extends VisioPackageError {
	constructor() {
		super(
			'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
			'Another part of the stencil shape reads a formatted cell; dependent caches cannot be recalculated safely.',
		);
	}
}

interface Reader {
	readonly sheetId: string;
	/** A top-level sheet: an instance without a `MasterShape` for it is that sheet itself. */
	readonly top: boolean;
	readonly cell: string;
	readonly source: string;
	readonly own: ReadonlyMap<string, Element>;
}
/** The master's formulas that read another sheet, found once per master. */
const readers = new WeakMap<Element, readonly Reader[]>();
function crossReaders(root: Element, check: () => void): readonly Reader[] {
	let result = readers.get(root);
	if (!result) {
		const found: Reader[] = [];
		for (const sheet of masterShapes(root)) {
			const own = masterCells(sheet, check);
			for (const [cell, node] of own) {
				const source = executableCellFormula(attribute(node, 'F'));
				if (source?.includes('!'))
					found.push({
						sheetId: attribute(sheet, 'ID') ?? '',
						top: sheet.parentNode?.parentNode === root,
						cell,
						source,
						own,
					});
			}
		}
		readers.set(root, (result = found));
	}
	return result;
}

/**
 * Refuses to format a sheet of a stencil instance when another sheet of that instance inherits a
 * formula that reads a formatted cell: the page holds only the inherited value, which would stay
 * as it was. (A swimlane's parts copy its fill in some chart styles.) Formulas written on the page
 * itself are judged by `assertFormattingDependencies`.
 */
export function assertNoStaleParts(
	target: FormattingInstance,
	changed: Iterable<string>,
	check: () => void,
): void {
	const masterRoot = target.template.ownerDocument?.documentElement;
	const editedId = attribute(target.template, 'ID');
	if (!masterRoot || editedId === undefined) return;
	const names = new Set([...changed].map((name) => name.toLowerCase()));
	const followed = crossReaders(masterRoot, check).filter(
		(reader) => reader.sheetId !== editedId && namesCell(reader.source, names),
	);
	if (!followed.length) return;
	let top = target.instance;
	while (
		!top.hasAttribute('Master') &&
		(top.parentNode?.parentNode as Element | null)?.localName === 'Shape'
	)
		top = top.parentNode!.parentNode as Element;
	const parts = new Map(
		[top, ...masterShapes(top)].map((part) => [attribute(part, 'MasterShape'), part]),
	);
	for (const reader of followed) {
		check();
		const local = masterCells(parts.get(reader.sheetId) ?? (reader.top ? top : undefined), check);
		const override = local.get(reader.cell);
		if (override && attribute(override, 'F') !== 'Inh') continue;
		// The cells the formula takes its value from now: an `IF` that can be settled reads one branch.
		const live = (ast: VisioFormulaAst): VisioFormulaReference[] => {
			if (ast.kind === 'call' && ast.name === 'IF' && ast.args.length === 3)
				try {
					const holds = evaluateVisioFormula(ast.args[0]!, (reference) => {
						const key = reference.cell.toLowerCase();
						const own = reference.shapeId === undefined || reference.shapeId === reader.sheetId;
						const node = own ? (local.get(key) ?? reader.own.get(key)) : undefined;
						// The condition reads another sheet: not settled here.
						if (!node || reference.sheet !== undefined) throw new Error();
						return visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U'));
					}).value;
					return live(ast.args[0]!).concat(live(ast.args[holds ? 1 : 2]!));
				} catch {
					// Both branches count.
				}
			return analyzeVisioFormula(ast).references;
		};
		let stale = true;
		try {
			const ast = parseVisioFormula(reader.source, { qualified: true });
			if (!analyzeVisioFormula(ast).dynamic)
				stale = live(ast).some(
					(reference) =>
						reference.shapeId === editedId &&
						reference.sheet === undefined &&
						names.has(canonicalCell(reference.cell)),
				);
		} catch {
			// What cannot be read is judged by the cell names it holds, and it holds one.
		}
		if (stale) throw new StalePartError();
	}
}

/**
 * Whether the part works this cell out from other cells and overwriting it would leave another part
 * stale. Such a cell of a group is kept, so that the rest of the selection can still be formatted.
 */
export function holdsPartsTogether(
	target: FormattingInstance,
	name: string,
	cell: Element | undefined,
	check: () => void,
): boolean {
	const formula = executableCellFormula(attribute(cell, 'F'));
	if (!formula || isThemeLookupFormula(formula)) return false;
	const { references, dynamic } = analyzeVisioFormula(formula, { qualified: true });
	if (!references.length && !dynamic) return false;
	try {
		assertNoStaleParts(target, [name], check);
		return false;
	} catch (error) {
		if (error instanceof StalePartError) return true;
		throw error;
	}
}
