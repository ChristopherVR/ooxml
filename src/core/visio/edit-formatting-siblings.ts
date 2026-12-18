import { executableCellFormula } from './cell-formula';
import type { FormattingInstance } from './edit-instance-format';
import { masterCells, masterShapes } from './edit-master-index';
import { VisioPackageError } from './package-common';
import { analyzeVisioFormula } from './formula-analyze';
import {
	evaluateVisioFormula,
	formulaFailure,
	parseVisioFormula,
	visioFormulaCachedValue,
	type VisioFormulaAst,
	type VisioFormulaReference,
} from './formula';
import { attribute, children } from './sheet';

/** An edit that would leave an inherited value of another part out of date, whichever part it is. */
export class StalePartError extends VisioPackageError {
	constructor() {
		super(
			'EDIT_UNSUPPORTED_FORMAT_DEPENDENCY',
			'Another part of the stencil shape takes a value from a formatted cell, and its cache cannot be recalculated safely.',
		);
	}
}

interface Reader {
	readonly sheetId: string;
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
					found.push({ sheetId: attribute(sheet, 'ID') ?? '', cell, source, own });
			}
		}
		readers.set(root, (result = found));
	}
	return result;
}

/** The page shape of each master sheet: the instance itself, and its parts by `MasterShape`. */
function pageParts(instance: Element, masterRoot: Element): Map<string, Element> {
	let top = instance;
	while (!top.hasAttribute('Master')) {
		const parent = top.parentNode?.parentNode as Element | null | undefined;
		if (parent?.localName !== 'Shape') break;
		top = parent;
	}
	const result = new Map<string, Element>();
	const sheets = children(children(masterRoot, 'Shapes')[0], 'Shape');
	if (sheets.length === 1) result.set(attribute(sheets[0]!, 'ID') ?? '', top);
	const pending = [top];
	while (pending.length) {
		const node = pending.pop()!;
		const id = attribute(node, 'MasterShape');
		if (id !== undefined) result.set(id, node);
		for (const container of children(node, 'Shapes')) pending.push(...children(container, 'Shape'));
	}
	return result;
}

/** The cells a formula takes its value from now: an `IF` this editor can settle reads one branch. */
function liveReferences(
	ast: VisioFormulaAst,
	settle: (condition: VisioFormulaAst) => boolean | undefined,
): VisioFormulaReference[] {
	if (ast.kind === 'call' && ast.name === 'IF' && ast.args.length === 3) {
		const [condition, yes, no] = ast.args as [VisioFormulaAst, VisioFormulaAst, VisioFormulaAst];
		const holds = settle(condition);
		if (holds !== undefined)
			return [
				...analyzeVisioFormula(condition).references,
				...liveReferences(holds ? yes : no, settle),
			];
	}
	return [...analyzeVisioFormula(ast).references];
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
	const names = new Set(
		[...changed].map((name) =>
			name
				.toLowerCase()
				.replace(/^character\.0\./, 'char.')
				.replace(/^paragraph\.0\./, 'para.'),
		),
	);
	const followed = crossReaders(masterRoot, check).filter(
		(reader) =>
			reader.sheetId !== editedId &&
			(reader.source.match(/[A-Za-z_][A-Za-z_0-9.]*/g) ?? []).some((token) =>
				names.has(token.toLowerCase()),
			),
	);
	if (!followed.length) return;
	const parts = pageParts(target.instance, masterRoot);
	for (const reader of followed) {
		check();
		const local = masterCells(parts.get(reader.sheetId), check);
		const override = local.get(reader.cell);
		if (override && attribute(override, 'F') !== 'Inh') continue;
		const settle = (condition: VisioFormulaAst): boolean | undefined => {
			try {
				return (
					evaluateVisioFormula(condition, (reference) => {
						const key = reference.cell.toLowerCase();
						const own = reference.shapeId === undefined || reference.shapeId === reader.sheetId;
						const node = own ? (local.get(key) ?? reader.own.get(key)) : undefined;
						if (!node || reference.sheet !== undefined)
							return formulaFailure('reference', 'The condition reads another sheet.');
						return visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U'));
					}).value !== 0
				);
			} catch {
				return undefined;
			}
		};
		let stale = true;
		try {
			const ast = parseVisioFormula(reader.source, { qualified: true });
			if (!analyzeVisioFormula(ast).dynamic)
				stale = liveReferences(ast, settle).some(
					(reference) =>
						reference.shapeId === editedId &&
						reference.sheet === undefined &&
						names.has(reference.cell.toLowerCase()),
				);
		} catch {
			// What cannot be read is judged by the cell names it holds, and it holds one.
		}
		if (stale) throw new StalePartError();
	}
}
