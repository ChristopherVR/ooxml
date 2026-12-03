import { textSizeFormula } from './edit-text-size-formula';
import { isLocalForeignFrameShape } from './edit-foreign-frame';
import { VISIO_NS, VISIO_LEGACY_NS, children, attribute } from './sheet';
import { fail } from './package-common';
import { forEachDescendantNS } from '../xml/index';
import { EDIT_MAX_CELLS } from './memory-budget';
import { independentTextFieldFormula } from './text-field-independent';
import { parseVisioFormula, analyzeVisioFormula, type VisioFormulaValue } from './formula';
import {
	executableCellFormula,
	inertDoubleClickFormula,
	shapeDataFormulaSection,
} from './cell-formula';
import { isClassifiedVisioFunction } from './formula-analyze';
import { isNativeGlueCell } from './edit-connector-glue';
import {
	DOCUMENT_PAGE,
	UnresolvedReference,
	referenceKey,
	visioRecalculationContext,
	type VisioRecalculationContext,
} from './edit-recalculate-context';

const DEFAULT_SHAPE_CELLS = (
	[
		['LocPinX', 'Width', 0.5],
		['LocPinY', 'Height', 0.5],
		['TxtWidth', 'Width', 1],
		['TxtHeight', 'Height', 1],
		['TxtPinX', 'Width', 0.5],
		['TxtPinY', 'Height', 0.5],
		['TxtLocPinX', 'TxtWidth', 0.5],
		['TxtLocPinY', 'TxtHeight', 0.5],
	] as const
).map(([cell, dimension, scale]) => ({
	cell,
	cellLower: cell.toLowerCase(),
	dimLower: dimension.toLowerCase(),
	formula: parseVisioFormula(`${dimension}*${scale}`),
}));

const isVisioEl = (node: ChildNode): node is Element =>
	node.nodeType === 1 &&
	((node as Element).namespaceURI === VISIO_NS ||
		(node as Element).namespaceURI === VISIO_LEGACY_NS);

export interface VisioCellKey {
	pageId: string;
	shapeId: string;
	cell: string;
}
export interface VisioRecalculationOptions {
	/** Page names and the page and document sheets that cross-page references resolve against. */
	context?: VisioRecalculationContext;
	pageContext?: ReadonlyMap<string, { pageNumber: number; pageCount: number }>;
	maxCells?: number;
	maxAffectedCells?: number;
	maxSteps?: number;
	maxDepth?: number;
	check?: () => void;
	/** Internal post-proof authorization of explicit local master move leaves only. */
	masterMovePins?: ReadonlySet<Element>;
	/** Internal authorization after proving an unglued local straight-line edit. */
	lineEditShapes?: ReadonlySet<Element>;
	/** Internal authorization of proven owned dynamic-glue connectors and their 2D targets. */
	glueShapes?: ReadonlySet<Element>;
	/** Internal authorization of the proven local parent-group Angle leaf only. */
	groupRotationCells?: ReadonlySet<Element>;
	/** Internal group-resize scope: read-only dependency discovery, or a proven local writer. */
	groupResizeShapes?: ReadonlySet<Element>;
	/**
	 * A cell caught in a dependency cycle keeps its cached value and is reported in `diagnostics`
	 * instead of refusing the whole recalculation. Default: refuse.
	 */
	cycles?: 'refuse' | 'keep';
	/**
	 * `affected`: a cell whose formula cannot be analysed (dynamic functions, unknown functions)
	 * is indexed as unevaluable instead of failing the whole index, so it refuses an edit only when
	 * the edit reaches it. A cell that may read cells its text does not name is assumed to be
	 * reached by every edit on its page. Default `document`: such a cell fails the index.
	 */
	scope?: 'document' | 'affected';
	/**
	 * Follow what the evaluator cannot prove statically instead of refusing: a computed INDIRECT or
	 * EVALCELL is resolved while evaluating, a function it cannot run keeps the cached result (and is
	 * reported in `diagnostics`), and a cell of a grouped, instanced or connected shape that the edit
	 * does not reach is read as an input. Set by `recalculateVisioCells`; other callers keep refusing.
	 */
	follow?: boolean;
	/** Receives one entry per cell that kept its cache because of a cycle. */
	diagnostics?: { code: string; message: string }[];
	/** The plain text of a shape for `TheText` readers; recalculation fills it from the pages. */
	textOf?: (pageId: string, shapeId: string) => string | undefined;
	/** `follow` only: the cells the edit reaches; any other cell of an unsafe shape is an input. */
	affected?: ReadonlySet<string>;
}
export interface IndexedCell extends VisioCellKey {
	node?: Element;
	formula?: ReturnType<typeof parseVisioFormula>;
	dependencies: string[];
	unsafe: boolean;
	/** Why the cell cannot be evaluated, when its formula was indexed as unevaluable. */
	refusal?: string;
	/** The formula may read cells it does not name: any edit on its page may reach it. */
	opaque?: boolean;
	/** `follow` only: the formula cannot be run here; its cached result stands in. */
	keepCache?: boolean;
	/** The formula reads a page or the document that cannot be resolved: every edit reports it. */
	crossUnresolved?: boolean;
	/** `follow` only: the cell sits on an unsafe shape but is a plain input when no edit reaches it. */
	fixedInput?: boolean;
	unit: VisioFormulaValue['unit'];
}
const cellContexts = new WeakMap<object, VisioRecalculationContext>();
/** The context a cell index was built with. */
export const indexContext = (cells: object) => cellContexts.get(cells);
export const key = (cell: VisioCellKey) =>
	`${cell.pageId}\0${cell.shapeId}\0${cell.cell.toLowerCase()}`;
export function parseKey(id: string): [string, string, string] {
	const first = id.indexOf('\0');
	const second = id.indexOf('\0', first + 1);
	return [id.slice(0, first), id.slice(first + 1, second), id.slice(second + 1)];
}
export function bound(value: number | undefined, fallback: number): number {
	const result = value ?? fallback;
	if (!Number.isSafeInteger(result) || result < 1)
		fail('INVALID_LIMITS', 'Invalid recalculation limit.');
	return result;
}
function cellUnit(name: string, relative: boolean): VisioFormulaValue['unit'] {
	if (/^(Angle|TxtAngle)$/i.test(name)) return 'angle';
	if (
		/^(Width|Height|PinX|PinY|LocPinX|LocPinY|BeginX|BeginY|EndX|EndY|TxtPinX|TxtPinY|TxtWidth|TxtHeight|TxtLocPinX|TxtLocPinY|LineWeight|Rounding|ImgOffsetX|ImgOffsetY|ImgWidth|ImgHeight)$/i.test(
			name,
		)
	)
		return 'length';
	return !relative && /\.[XY]\d+$/i.test(name) ? 'length' : 'scalar';
}
/** All local sheets participate, including sections, named rows, and static Sheet.ID references. */
/** `TRUE` and `FALSE` parse as names; they are the ShapeSheet's constants 1 and 0, not cells. */
export const isBooleanLiteral = (ref: { shapeId?: string; cell: string }): boolean =>
	ref.shapeId === undefined && /^(true|false)$/i.test(ref.cell);

export function indexCells(
	roots: ReadonlyMap<string, Element>,
	options: VisioRecalculationOptions & {
		/** A formatting preflight only needs formula refusals from its target page. */
		formulaPageId?: string;
	},
) {
	const cells = new Map<string, IndexedCell>();
	const context = options.context ?? visioRecalculationContext(roots);
	if (context) cellContexts.set(cells, context);
	const maxCells = bound(options.maxCells, EDIT_MAX_CELLS);
	const add = (item: IndexedCell) => {
		const id = key(item);
		if (cells.has(id)) fail('EDIT_AMBIGUOUS_CELL', 'Duplicate local ShapeSheet cell.');
		cells.set(id, item);
		if (cells.size > maxCells)
			fail(
				'LIMIT_FORMULA_CELLS',
				`This drawing is too large to edit: an edit follows at most ${maxCells} ShapeSheet cells.`,
			);
	};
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
		const sheets: { node: Element; shapeId: string; unsafe: boolean; inputOnly?: boolean }[] = [];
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
		if (storedSheet && !children(root, 'PageSheet').length)
			sheets.push({ node: storedSheet, shapeId: '', unsafe: false, inputOnly: true });
		if (pageId === DOCUMENT_PAGE)
			sheets.push({ node: root, shapeId: '', unsafe: false, inputOnly: true });
		for (const sheet of sheets) {
			const addNode = (
				node: Element,
				cell: string,
				relative = false,
				deleted = false,
				glue = false,
			) => {
				indexedNodes.add(node);
				const item: IndexedCell = {
					pageId,
					shapeId: sheet.shapeId,
					cell,
					node,
					unsafe: sheet.unsafe || deleted,
					dependencies: [],
					unit: cellUnit(cell, relative),
				};
				const source = attribute(node, 'F');
				// Native dynamic glue is re-evaluated by Visio; the editor reads and writes its caches.
				if (
					inspectFormulas &&
					!sheet.inputOnly &&
					executableCellFormula(source) &&
					!independentTextFieldFormula(node, source!) &&
					!inertDoubleClickFormula(cell, source!) &&
					!(glue && isNativeGlueCell(cell, source!)) &&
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
						// A size measured from the shape's own text reads only the cells it names; the
						// text itself is followed after text edits (edit-text-size.ts).
						const plain = analyzeVisioFormula(item.formula, {
							shapeTextReads: true,
							literalIndirect: true,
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
						item.dependencies = analysis.references
							.filter((ref) => !isBooleanLiteral(ref))
							.map((ref) => referenceKey(ref, { pageId, shapeId: sheet.shapeId }, context));
					} catch (error) {
						if (error instanceof UnresolvedReference && options.follow === true && lenient) {
							// Another page or the document that cannot be followed: the cache stands in, reported.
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
				if (source === 'Inh') item.unsafe = true;
				else if (options.follow && sheet.unsafe && !deleted && !item.refusal)
					item.fixedInput = true;
				add(item);
			};
			const glue = connectors.has(sheet.shapeId);
			for (let cur = sheet.node.firstChild; cur; cur = cur.nextSibling) {
				if (!isVisioEl(cur)) continue;
				if (cur.localName === 'Cell') {
					addNode(cur, attribute(cur, 'N') ?? '', false, false, glue);
				} else if (cur.localName === 'Section') {
					// VSDX stores Shape Data as Property; ShapeSheet formulas address it as Prop.
					const name = shapeDataFormulaSection(attribute(cur, 'N') ?? '');
					const prefix =
						name === 'Geometry' ? `Geometry${Number(attribute(cur, 'IX') ?? '0') + 1}` : name;
					const delAttr = attribute(cur, 'Del');
					const deleted = delAttr === '1' || delAttr === 'true';
					const indexedRow =
						name === 'Geometry' ||
						name === 'Controls' ||
						name === 'Scratch' ||
						name === 'Connection';
					const namedValueSection = name === 'User' || name === 'Prop';
					for (let sCur = cur.firstChild; sCur; sCur = sCur.nextSibling) {
						if (!isVisioEl(sCur)) continue;
						if (sCur.localName === 'Cell') {
							addNode(sCur, `${prefix}.${attribute(sCur, 'N') ?? ''}`, false, deleted);
						} else if (sCur.localName === 'Row') {
							const rowName = attribute(sCur, 'N');
							const ix = attribute(sCur, 'IX') ?? '0';
							const rowDelAttr = attribute(sCur, 'Del');
							const rowDeleted = deleted || rowDelAttr === '1' || rowDelAttr === 'true';
							const rowRelative = (attribute(sCur, 'T') ?? '').startsWith('Rel');
							const rowLabel = rowName ?? ix;
							for (let rCur = sCur.firstChild; rCur; rCur = rCur.nextSibling) {
								if (!isVisioEl(rCur) || rCur.localName !== 'Cell') continue;
								const n = attribute(rCur, 'N') ?? '';
								const rowCell = indexedRow
									? `${prefix}.${n}${ix}`
									: n === 'Value' && namedValueSection
										? `${prefix}.${rowLabel}`
										: `${prefix}.${rowLabel}.${n}`;
								addNode(rCur, rowCell, rowRelative, rowDeleted);
							}
						}
					}
				}
			}
			if (sheet.shapeId) {
				const shapePrefix = `${pageId}\0${sheet.shapeId}\0`;
				for (const def of DEFAULT_SHAPE_CELLS) {
					const id = `${shapePrefix}${def.cellLower}`;
					if (!cells.has(id)) {
						cells.set(id, {
							pageId,
							shapeId: sheet.shapeId,
							cell: def.cell,
							unsafe: sheet.unsafe,
							unit: 'length',
							dependencies: [`${shapePrefix}${def.dimLower}`],
							formula: def.formula,
						});
						if (cells.size > maxCells)
							fail(
								'LIMIT_FORMULA_CELLS',
								`This drawing is too large to edit: an edit follows at most ${maxCells} ShapeSheet cells.`,
							);
					}
				}
			}
		}
		// Formula-bearing markup outside admitted sheet cells has no proven dependency scope.
		const unknownFormula = () =>
			fail(
				'EDIT_UNKNOWN_DEPENDENCY',
				'Formula outside admitted ShapeSheet cells has unknown dependencies.',
			);
		if (pageId === DOCUMENT_PAGE) continue;
		if (root.hasAttribute('F') && !indexedNodes.has(root)) unknownFormula();
		forEachDescendantNS(
			root,
			(node) => {
				options.check?.();
				return node.hasAttribute('F') && !indexedNodes.has(node);
			},
			unknownFormula,
		);
	}
	return cells;
}
