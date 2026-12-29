import type { Cell, Cells, RawShape, Sheet } from './sheet';
import {
	CUSTOM_PATTERN_CELLS,
	isCustomPattern,
	type CustomPatternCell,
} from './custom-pattern-cells';
import { customPatternName } from './custom-pattern-source';
import { cellUnit } from './edit-recalculate-types';
import {
	evaluateVisioFormula,
	formulaFailure,
	parseVisioFormula,
	visioFormulaCachedValue,
	VisioFormulaError,
	type VisioFormulaAst,
	type VisioFormulaReference,
} from './formula';
import { evaluateFormulaText } from './formula-text-functions';
import type { VisioGeometry, VisioShape } from './model';
import { visitShapeSheets, type ShapeContext } from './shapes';
import { visitSheetCells } from './sheet-lookup';

/** What the search may read on one page: sheets, and cells followed for one pattern. */
const MAX_SHEETS = 5000;
const MAX_STEPS = 32;
/** The longest name, and the text of cells it may be made of, in characters. */
const MAX_NAME = 1024;
const MAX_TEXT = 4096;

/** The sheet a formula is in. */
interface Place {
	sheet: Sheet;
	/** What the page saves of it; a cell that is not in here has the formula of the master. */
	own: Sheet | undefined;
	/** The shapes of the instance it belongs to, by their IDs in the master. */
	instance?: ReadonlyMap<string, string> | undefined;
	cells?: Map<string, Found>;
}
interface Found {
	cell: Cell;
	place: Place;
	/** `Sheet.n` in its formula is a shape of the master. */
	inMaster: boolean;
}
class TooManySheets extends Error {}

function cellsOf(place: Place): Map<string, Found> {
	if (place.cells) return place.cells;
	const found = (place.cells = new Map<string, Found>());
	visitSheetCells(place.sheet, place.own, (cells, own, names) => {
		for (const [key, cell] of cells) {
			const local = own?.get(key);
			const inMaster = !!place.instance && (!local || local.formula === 'Inh');
			for (const name of names(key)) found.set(name.toLowerCase(), { cell, place, inMaster });
		}
	});
	return found;
}

/** The shapes of an instance by their IDs in its master, the shape of the master itself included. */
function instanceShapes(root: RawShape, master: readonly RawShape[]): Map<string, string> {
	const ids = new Map<string, string>();
	if (master.length === 1) ids.set(master[0]!.id, root.id);
	const pending = [...root.children];
	while (pending.length) {
		const { id, attributes, children } = pending.pop()!;
		const inMaster = id.includes(':master:') ? id.split(':').pop() : attributes.get('MasterShape');
		if (inMaster !== undefined && !ids.has(inMaster)) ids.set(inMaster, id);
		pending.push(...children);
	}
	return ids;
}

/** Reads the sheets of a page's shapes when they are asked for, with all of the same outermost shape. */
function sheetReader(raw: readonly RawShape[], context: ShapeContext) {
	const written = new Map<string, { shape: RawShape; root: RawShape }>();
	for (const root of raw)
		for (const pending = [root]; pending.length;) {
			const shape = pending.pop()!;
			if (!written.has(shape.id)) written.set(shape.id, { shape, root });
			pending.push(...shape.children);
		}
	const places = new Map<string, Place>();
	const done = new Set<RawShape>();
	const reading: ShapeContext = {
		...context,
		consumeExpansion: () => {
			if (places.size >= MAX_SHEETS) throw new TooManySheets();
		},
	};
	return (id: string): Place | undefined => {
		// A member only the master has is `instance:master:member`.
		const root = written.get(id.split(':master:')[0]!)?.root;
		if (root && !done.has(root)) {
			done.add(root);
			const instances = new Map<string, ReadonlyMap<string, string>>();
			visitShapeSheets([root], reading, (shape, sheet, original) => {
				if (places.size >= MAX_SHEETS) throw new TooManySheets();
				const master = original.attributes.get('Master');
				if (master !== undefined) {
					const ids = instanceShapes(shape, context.masters.get(master) ?? []);
					for (const member of ids.values()) instances.set(member, ids);
				}
				places.set(shape.id, {
					sheet,
					own: written.get(shape.id)?.shape,
					instance: instances.get(shape.id),
				});
			});
		}
		return places.get(id);
	};
}

/**
 * Gives the patterns whose cell does not name a master itself the name Visio 16 finds for them
 * (`custom-pattern-names-native.md`): the cell may refer to another cell, also with `SETATREF`, choose
 * with `IF`, or take the name from cells. Their formulas become a plain `USE("name")`. Cells it
 * cannot follow stay as they are.
 */
export function namePatterns(
	shapes: readonly VisioShape[],
	patterned: ReadonlyMap<VisioGeometry[], Cells>,
	raw: readonly RawShape[],
	pageSheet: Sheet,
	documentSheet: () => Sheet,
	context: ShapeContext,
): void {
	const unnamed: { id: string; cells: Cells; names: CustomPatternCell[] }[] = [];
	for (const pending = [...shapes]; pending.length;) {
		const shape = pending.pop()!;
		pending.push(...shape.children);
		const cells = patterned.get(shape.geometry);
		if (!cells) continue;
		const names = CUSTOM_PATTERN_CELLS.filter(
			(cell) => isCustomPattern(cells, cell) && customPatternName(cells, cell) === undefined,
		);
		if (names.length) unnamed.push({ id: shape.id, cells, names });
	}
	if (!unnamed.length) return;
	const page: Place = { sheet: pageSheet, own: pageSheet };
	let document: Place | undefined;
	const placeOf = sheetReader(raw, context);
	const find = (reference: VisioFormulaReference, from: Found): Found | undefined => {
		const { shapeId, sheet, cell } = reference;
		if (reference.page !== undefined) return undefined;
		let place: Place | undefined = from.place;
		if (sheet === 'page') place = page;
		else if (sheet === 'doc') {
			if (!document) {
				const own = documentSheet();
				document = { sheet: own, own };
			}
			place = document;
		} else if (shapeId !== undefined) {
			const id = from.inMaster ? from.place.instance!.get(shapeId) : shapeId;
			place = id === undefined ? undefined : placeOf(id);
		}
		return place && cellsOf(place).get(cell.toLowerCase());
	};
	/** What the pattern that is followed may still read of the text in cells. */
	let text = 0;
	/** The formula with the saved values of the cells it reads in their place. */
	const filled = (node: VisioFormulaAst, from: Found): VisioFormulaAst => {
		if (node.kind === 'unary') return { ...node, operand: filled(node.operand, from) };
		if (node.kind === 'binary')
			return { ...node, left: filled(node.left, from), right: filled(node.right, from) };
		if (node.kind === 'call')
			return { ...node, args: node.args.map((argument) => filled(argument, from)) };
		if (node.kind !== 'reference') return node;
		if (/^(true|false)$/i.test(node.reference.cell) && node.reference.shapeId === undefined)
			return { kind: 'number', value: /^t/i.test(node.reference.cell) ? 1 : 0, unit: 'scalar' };
		const cell = find(node.reference, from)?.cell;
		if (cell?.value === undefined || cell.error !== undefined)
			return formulaFailure('value', 'The cell has no saved value');
		if (cell.unit === 'STR') {
			text -= cell.value.length;
			return text < 0
				? formulaFailure('limit', 'Too much text for a name')
				: { kind: 'string', value: cell.value };
		}
		const value = visioFormulaCachedValue(cell.value, cell.unit);
		// Visio saves a length in inches without its unit.
		if (!cell.unit) value.unit = cellUnit(node.reference.cell, false);
		return { kind: 'number', ...value };
	};
	const number = (node: VisioFormulaAst) =>
		evaluateVisioFormula(node, () => formulaFailure('value', 'Not a saved value'));
	const textOf = (node: VisioFormulaAst): string =>
		evaluateFormulaText(node, {
			number,
			tick: context.checkTime,
			maxText: MAX_TEXT,
			reserveRepeatedText: () => formulaFailure('unsupported', 'Repeated text in a name'),
		});
	const follow = (from: Found | undefined, steps: number): string | undefined => {
		const { formula, inheritedFormula } = from?.cell ?? {};
		const source = formula === 'Inh' ? inheritedFormula : formula;
		return source && steps < MAX_STEPS
			? nameIn(parseVisioFormula(source, { qualified: true }), from!, steps + 1)
			: undefined;
	};
	const nameIn = (node: VisioFormulaAst, from: Found, steps: number): string | undefined => {
		if (node.kind === 'reference') return follow(find(node.reference, from), steps);
		if (node.kind !== 'call') return undefined;
		const [first, ...rest] = node.args;
		if (!first) return undefined;
		if (node.name === 'USE') return textOf(filled(first, from));
		// With an error in the first argument of IFERROR nothing is found.
		if (['GUARD', 'THEMEGUARD', 'SETATREFEXPR', 'IFERROR'].includes(node.name))
			return nameIn(first, from, steps);
		// It has the value of the cell that a new value would be written to.
		if (node.name === 'SETATREF')
			return first.kind === 'reference' ? nameIn(first, from, steps) : undefined;
		if (node.name === 'IF' && rest.length === 2)
			return nameIn(rest[number(filled(first, from)).value ? 0 : 1]!, from, steps);
		return undefined;
	};
	for (const { id, cells, names } of unnamed)
		for (const cell of names)
			try {
				context.checkTime();
				text = MAX_TEXT;
				const place = placeOf(id);
				const name = place && follow(cellsOf(place).get(cell.toLowerCase()), 0);
				if (name && name.length <= MAX_NAME)
					cells.set(cell, { value: '254', formula: `USE("${name.replaceAll('"', '""')}")` });
			} catch (error) {
				// The rest of the page is too large to search; or this formula is not one it can follow.
				if (error instanceof TooManySheets) return;
				if (!(error instanceof VisioFormulaError)) throw error;
			}
}
