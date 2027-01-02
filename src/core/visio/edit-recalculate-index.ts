import { textSizeFormula } from './edit-text-size-formula';
import { isLocalForeignFrameShape } from './edit-foreign-frame';
import { children, attribute } from './sheet';
import { fail } from './package-common';
import { forEachDescendantNS } from '../xml/index';
import { editMaxCells, FormulaHeap } from './memory-budget';
import { independentTextFieldFormula } from './text-field-independent';
import { parseVisioFormula, analyzeVisioFormula, type VisioFormulaAst } from './formula';
import { executableCellFormula, inertDoubleClickFormula } from './cell-formula';
import { isClassifiedVisioFunction } from './formula-analyze';
import { literalShapeCategories } from './edit-recalculate-category';
import { isNativeGlueCell } from './edit-connector-glue';
import {
	DOCUMENT_PAGE,
	MAX_FORMULA,
	longFormulaReads,
	namesOtherSheet,
	UnresolvedReference,
	referenceKey,
	visioRecalculationContext,
} from './edit-recalculate-context';

import {
	bound,
	cellContexts,
	isBooleanLiteral,
	key,
	type IndexedCell,
	type VisioRecalculationOptions,
} from './edit-recalculate-types';
export {
	bound,
	indexContext,
	isBooleanLiteral,
	key,
	parseKey,
	sameMeasure,
	type IndexedCell,
	type VisioCellKey,
	type VisioRecalculationOptions,
} from './edit-recalculate-types';

import { VisioCellIndex, plainCell, type IndexedSheet, type NamedCell } from './edit-cell-index';
import { followStoredFormula } from './edit-recalculate-stored';
import { registerInheritedInputs } from './edit-recalculate-inherited';
import { framesBetween, sheetsNamed, unnamedReads } from './formula-unnamed-reads';

/**
 * A formula with each `SETATREF(cell, ...)` replaced by the cell: that is what it evaluates to, and
 * its second argument only runs when a new value is written (`edit-formula-writer.ts`).
 * https://learn.microsoft.com/en-us/office/client-developer/visio/setatref-function
 */
function redirectedValue(node: VisioFormulaAst): VisioFormulaAst {
	if (node.kind === 'unary') return { ...node, operand: redirectedValue(node.operand) };
	if (node.kind === 'binary')
		return { ...node, left: redirectedValue(node.left), right: redirectedValue(node.right) };
	if (node.kind !== 'call') return node;
	const target = node.args[0];
	if (node.name === 'SETATREF')
		return target?.kind === 'reference' && node.args.length < 3 ? target : node;
	return { ...node, args: node.args.map(redirectedValue) };
}

/** All local sheets participate, including sections, named rows, and static Sheet.ID references. */
export function indexCells(
	roots: ReadonlyMap<string, Element>,
	options: VisioRecalculationOptions & {
		/** A formatting preflight only needs formula refusals from its target page. */
		formulaPageId?: string;
	},
): VisioCellIndex {
	const context = options.context ?? visioRecalculationContext(roots);
	const stored = options.follow === true || options.storedSheets === true;
	const maxCells = bound(options.maxCells, context?.maxCells ?? editMaxCells());
	const cells = new VisioCellIndex(maxCells);
	const formulas = new FormulaHeap(context?.memory);
	if (context) cellContexts.set(cells, context);
	for (const [pageId, root] of roots) {
		if (root.hasAttribute('F'))
			fail('EDIT_UNKNOWN_DEPENDENCY', 'Page root formula has unknown dependency scope.');
		const indexedNodes = new Set<Element>();
		const inspectFormulas = options.formulaPageId === undefined || options.formulaPageId === pageId;
		const connected = new Set<string>(),
			connectors = new Set<string>();
		for (const container of children(root, 'Connects'))
			for (const connection of children(container, 'Connect')) {
				for (const attr of ['FromSheet', 'ToSheet']) {
					const id = attribute(connection, attr);
					if (id) connected.add(id);
				}
				const from = attribute(connection, 'FromSheet');
				if (from) connectors.add(from);
			}
		const sheets: Omit<IndexedSheet, 'pageId'>[] = [];
		const ids = new Set<string>();
		const visit = (parent: Element, inherited: boolean, nested: boolean) => {
			for (const container of children(parent, 'Shapes'))
				for (const node of children(container, 'Shape')) {
					options.check?.();
					const shapeId = attribute(node, 'ID');
					if (!shapeId || ids.has(shapeId)) fail('INVALID_SHAPE_ID', 'Shape IDs must be unique.');
					ids.add(shapeId);
					const unsafe =
						inherited ||
						nested ||
						node.hasAttribute('Master') ||
						node.hasAttribute('MasterShape') ||
						attribute(node, 'Type') === 'Group' ||
						(!isLocalForeignFrameShape(node) &&
							((attribute(node, 'Type') !== undefined && attribute(node, 'Type') !== 'Shape') ||
								children(node, 'ForeignData').length > 0 ||
								children(node, 'Rel').length > 0)) ||
						(connected.has(shapeId) && !options.glueShapes?.has(node)) ||
						(!options.lineEditShapes?.has(node) &&
							children(node, 'Cell').some(
								(cell) =>
									/^(BeginX|BeginY|EndX|EndY)$/i.test(attribute(cell, 'N') ?? '') ||
									(attribute(cell, 'N')?.toLowerCase() === 'oned' &&
										(attribute(cell, 'V') !== '0' ||
											!!executableCellFormula(attribute(cell, 'F')) ||
											attribute(cell, 'F') === 'Inh')),
							)) ||
						children(node, 'Shapes').length > 0 ||
						['1', 'true'].includes(attribute(node, 'Del') ?? '');
					sheets.push({
						node,
						shapeId,
						unsafe: options.groupResizeShapes?.has(node) ? false : unsafe,
					});
					visit(node, unsafe, true);
				}
		};
		visit(root, false, false);
		for (const node of children(root, 'PageSheet'))
			sheets.push({ node, shapeId: '', unsafe: false });
		// The page sheet of a drawing sits in the pages part: its cells are inputs, never rewritten.
		const storedSheet = context?.pageSheets.get(pageId);
		if (storedSheet && !children(root, 'PageSheet').length && stored)
			sheets.push({
				node: storedSheet,
				shapeId: '',
				unsafe: false,
				inputOnly: true,
				stored: 'pages',
			});
		if (pageId === DOCUMENT_PAGE && stored)
			sheets.push({
				node: root,
				shapeId: '',
				unsafe: false,
				inputOnly: true,
				stored: 'document',
			});
		for (const sheet of sheets) {
			// Only sheets admitted by the local group-resize proof use Visio TYPE's group code.
			const localGroup =
				!sheet.unsafe &&
				options.groupResizeShapes?.has(sheet.node) &&
				attribute(sheet.node, 'Type') === 'Group' &&
				!sheet.node.hasAttribute('Master') &&
				!sheet.node.hasAttribute('MasterShape');
			const canReadCategories =
				options.follow === true &&
				options.scope === 'affected' &&
				!sheet.unsafe &&
				!!sheet.shapeId &&
				sheet.node.parentNode?.parentNode === root;
			let categories: readonly string[] | null | undefined;
			const glue = connectors.has(sheet.shapeId);
			const entry: IndexedSheet = {
				...sheet,
				pageId,
				localGroup: !!localGroup,
				follow: options.follow === true,
			};
			// Only a cell with a formula can depend on another one; the index makes the rest on demand.
			const read = (place: NamedCell): IndexedCell | undefined => {
				const { node, cell } = place;
				if (!node.hasAttribute('F')) return undefined;
				indexedNodes.add(node);
				const source = attribute(node, 'F');
				if (!executableCellFormula(source)) return undefined;
				formulas.add(source!);
				const item = plainCell(entry, place);
				// A named value of a stored sheet is recalculated and saved with its part; the page
				// size and the other cells of those sheets are only read (see edit-page-size.ts).
				const recalculated =
					sheet.stored !== undefined &&
					(options.follow === true || options.storedValues === true) &&
					options.scope === 'affected' &&
					/^(user|prop|scratch)\./i.test(cell);
				// Native dynamic glue is re-evaluated by Visio; the editor reads and writes its caches.
				if (sheet.inputOnly && !recalculated) {
					if (executableCellFormula(source))
						followStoredFormula(item, source!, context, options.follow);
				} else if (
					inspectFormulas &&
					executableCellFormula(source) &&
					!independentTextFieldFormula(node, source!) &&
					!inertDoubleClickFormula(cell, source!) &&
					!(glue && node.parentNode === sheet.node && isNativeGlueCell(cell, source!)) &&
					// A trigger only counts events of the sheet it names; an unglued connector keeps one
					// (Visio's freshly dropped connector names its own sheet).
					!(/^(BegTrigger|EndTrigger)$/.test(cell) && isNativeGlueCell(cell, source!))
				) {
					const lenient = options.scope === 'affected';
					const unprovable = (message: string, opaque: boolean) => {
						if (!lenient) fail('EDIT_UNKNOWN_DEPENDENCY', message);
						item.unsafe = true;
						item.refusal = message;
						if (opaque) item.opaque = true;
					};
					try {
						item.formula = parseVisioFormula(source!, { qualified: true });
						if (options.follow && /SETATREF\s*\(/i.test(source!))
							item.formula = redirectedValue(item.formula);
						if (canReadCategories && /\bHASCATEGORY\s*\(/i.test(source!)) {
							if (categories === undefined) categories = literalShapeCategories(sheet.node) ?? null;
							if (categories) item.shapeCategories = categories;
						}
						// A size measured from the shape's own text reads only the cells it names; the
						// text itself is followed after text edits (edit-text-size.ts).
						const plain = analyzeVisioFormula(item.formula, {
							shapeTextReads: true,
							literalIndirect: true,
							...(item.shapeCategories ? { shapeCategories: item.shapeCategories } : {}),
						});
						const analysis = (plain.dynamic && textSizeFormula(item.formula)) || plain;
						const follows = options.follow === true && lenient;
						const dynamicCalls = 'dynamicCalls' in analysis ? analysis.dynamicCalls : [];
						const resolvable = dynamicCalls.every(
							(name) => name === 'INDIRECT' || name === 'EVALCELL',
						);
						if (follows && analysis.unsupportedFunctions.length === 0 && resolvable) {
							// Resolved per evaluation; the reads the text does not name make it page-wide.
							if (analysis.dynamic) item.opaque = true;
						} else if (
							follows &&
							(analysis.dynamic || analysis.unsupportedFunctions.length) &&
							!textSizeFormula(item.formula) &&
							// Drawn geometry data: a stale copy would draw the wrong outline.
							!analysis.unsupportedFunctions.some((name) => name === 'POLYLINE' || name === 'NURBS')
						) {
							// DEPENDSON names its dependencies; the other dynamic functions may read more.
							item.keepCache = true;
							if (
								dynamicCalls.some((name) => name !== 'DEPENDSON' && isClassifiedVisioFunction(name))
							)
								item.opaque = true;
						} else if (analysis.dynamic) {
							if (!lenient)
								fail(
									'EDIT_DYNAMIC_DEPENDENCY',
									'Dynamic ShapeSheet dependencies cannot be safely edited.',
								);
							unprovable(
								`${cell} on shape ${sheet.shapeId || 'page'} has dynamic ShapeSheet dependencies that cannot be followed.`,
								'opaque' in analysis && analysis.opaque,
							);
						}
						const own = { pageId, shapeId: sheet.shapeId };
						item.dependencies = analysis.references
							.filter((ref) => !isBooleanLiteral(ref))
							.map((ref) => referenceKey(ref, own, context));
						const unnamed = follows ? unnamedReads(source!) : undefined;
						if (unnamed) {
							const named = [...sheetsNamed(source!)].filter((id) => ids.has(id));
							const elsewhere = analysis.references.filter(({ page }) => page !== undefined);
							const inputs = [{}, ...named.map((shapeId) => ({ shapeId })), ...elsewhere];
							const reads = inputs.flatMap((ref) =>
								unnamed.cells.map((cell) => referenceKey({ ...ref, cell }, own, context)),
							);
							const shapes = sheets.filter((item) => named.includes(item.shapeId));
							for (const around of framesBetween([sheet.node, ...shapes.map(({ node }) => node)]))
								for (const cell of unnamed.cells)
									if (unnamed.around(cell.toLowerCase()))
										reads.push(key({ pageId, shapeId: attribute(around, 'ID') ?? '', cell }));
							item.dependencies = [...new Set([...item.dependencies, ...reads])];
						}
					} catch (error) {
						if (error instanceof UnresolvedReference && options.follow === true && lenient) {
							// Another page or the document that cannot be followed: the cache stands in, reported.
							item.keepCache = true;
							item.crossUnresolved = true;
							item.dependencies = [];
						} else if (
							options.follow === true &&
							lenient &&
							source!.length > MAX_FORMULA &&
							longFormulaReads(source!, context?.longScan)
						) {
							// Too long to parse, and it names another page or the document: its cache stands
							// in and is reported, as the page that reads it is part of this recalculation.
							item.keepCache = true;
							item.crossUnresolved = true;
							item.dependencies = [];
						} else
							unprovable(
								`Cannot prove ShapeSheet dependency closure: ${error instanceof Error ? error.message : 'invalid formula'}`,
								true,
							);
					}
				}
				if (recalculated && executableCellFormula(source)) {
					if (
						item.formula &&
						!item.unsafe &&
						!item.keepCache &&
						!item.opaque &&
						!item.crossUnresolved
					)
						item.stored = sheet.stored!;
					else {
						// Whatever this evaluator cannot run on a stored sheet keeps its cache, reported.
						delete item.formula;
						delete item.refusal;
						delete item.opaque;
						delete item.keepCache;
						delete item.crossUnresolved;
						item.unsafe = false;
						item.dependencies = [];
						followStoredFormula(item, source!, context, options.follow);
					}
				}
				if (item.refusal) delete item.fixedInput;
				return item;
			};
			cells.addSheet(entry, read);
			if (sheet.shapeId && options.follow && sheet.unsafe)
				registerInheritedInputs(cells, `${pageId}\0${sheet.shapeId}\0`, sheet.node, maxCells);
		}
		// Formula-bearing markup outside admitted sheet cells has no proven dependency scope.
		const unknownFormula = () =>
			fail(
				'EDIT_UNKNOWN_DEPENDENCY',
				'Formula outside admitted ShapeSheet cells has unknown dependencies.',
			);
		if (pageId === DOCUMENT_PAGE) continue;
		// A page indexed only to read, or as a reader, may hold markup that cannot reach the edit.
		const loose = options.looseFormulas?.has(pageId) === true;
		const unplaced = (node: Element) =>
			node.hasAttribute('F') &&
			!indexedNodes.has(node) &&
			(!loose || namesOtherSheet(node.getAttribute('F')));
		if (unplaced(root)) unknownFormula();
		forEachDescendantNS(
			root,
			(node) => {
				options.check?.();
				return unplaced(node);
			},
			unknownFormula,
		);
	}
	return cells;
}
