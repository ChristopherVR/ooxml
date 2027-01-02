import { executableCellFormula } from './cell-formula';
import {
	followsConnectorEnds,
	matchesConnectorTransform,
	type ConnectorTransformCell,
} from './connector-transform';
import type { VisioConnectorRoute } from './edit-connector-commands';
import type { MasterTemplate } from './edit-text-instance';
import { visioFormulaCachedValue } from './formula';
import { fail, VisioPackageError } from './package-common';
import { attribute, children } from './sheet';

/**
 * Stencil (master) instances on the pages of one edit, with the single master shape each
 * inherits from. Masters are read asynchronously before the edits run, so the synchronous glue
 * and routing code can ask for a shape's master cells. Keyed by the page's shape element, which
 * lives only as long as the transaction that registered it.
 */
const templates = new WeakMap<Element, Element>();

const topShapes = (root: Element): Element[] => children(children(root, 'Shapes')[0], 'Shape');
const deleted = (node: Element) => ['1', 'true'].includes(attribute(node, 'Del') ?? '');
/**
 * A one-shape instance, or the instance of a group master (an org chart position), which glues
 * and routes through its master's root cells.
 */
const registrable = (shape: Element) =>
	['Shape', 'Group', undefined].includes(attribute(shape, 'Type')) &&
	!children(shape, 'ForeignData').length &&
	!deleted(shape);

/**
 * Resolve the master of every top-level stencil instance on these pages. Instances
 * whose master cannot be merged exactly (chained masters, pictures of their own) are left out and
 * stay refused wherever a master is not allowed.
 */
export async function registerStencilShapes(
	roots: ReadonlyMap<string, Element>,
	template: MasterTemplate,
	check: () => void,
): Promise<void> {
	for (const root of roots.values())
		for (const shape of topShapes(root)) {
			const master = attribute(shape, 'Master');
			if (master === undefined || shape.hasAttribute('MasterShape') || !registrable(shape))
				continue;
			check();
			try {
				const source = await template(master);
				if (
					registrable(source) &&
					!source.hasAttribute('Master') &&
					!source.hasAttribute('MasterShape')
				)
					templates.set(shape, source);
			} catch (error) {
				if (!(error instanceof VisioPackageError) || error.code.startsWith('LIMIT_')) throw error;
			}
		}
}

/** The master shape a registered stencil instance inherits from. */
export const stencilTemplate = (shape: Element | undefined): Element | undefined =>
	shape ? templates.get(shape) : undefined;

/** For tests and for shapes created during an edit (a dropped master instance). */
export function registerStencilShape(shape: Element, template: Element): void {
	templates.set(shape, template);
}

const cellMap = (parent: Element | undefined) =>
	new Map(children(parent, 'Cell').map((node) => [attribute(node, 'N') ?? '', node]));

/** The cells in effect on a shape: its master's, overridden by local cells that carry a value. */
export function effectiveCells(shape: Element): Map<string, Element> {
	const result = cellMap(templates.get(shape));
	for (const [name, node] of cellMap(shape)) if (node.hasAttribute('V')) result.set(name, node);
	return result;
}

/** A cached number of an effective cell, or the fallback when the cell is absent. */
export function effectiveNumber(
	cells: ReadonlyMap<string, Element>,
	name: string,
	fallback?: number,
): number {
	const node = cells.get(name);
	if (!node && fallback !== undefined) return fallback;
	if (!node || node.hasAttribute('E'))
		fail('UNSUPPORTED_GEOMETRY_EDIT', `The stencil shape has no usable ${name}.`);
	const value = visioFormulaCachedValue(attribute(node, 'V') ?? '', attribute(node, 'U')).value;
	if (!Number.isFinite(value) || Math.abs(value) > 1e6)
		fail('UNSUPPORTED_GEOMETRY_EDIT', `${name} of the stencil shape is out of range.`);
	return value;
}

/** The first of a shape's Geometry sections, which holds the route of a connector. */
export const isFirstPath = (section: Element): boolean =>
	attribute(section, 'N') === 'Geometry' && (attribute(section, 'IX') ?? '0') === '0';
/** The master draws more than the route: see `followStencilPaths`. */
export const hasFurtherPaths = (template: Element): boolean =>
	children(template, 'Section').some(
		(node) => attribute(node, 'N') === 'Geometry' && !isFirstPath(node),
	);

/**
 * A section's rows with their zero-based index: the IX attribute, or for a named row that has
 * none (Visio's org chart Belt masters name their Connection rows Top, Left, Right, Bottom) its
 * position in the section.
 */
const sectionRows = (shape: Element | undefined, name: string) =>
	children(shape, 'Section')
		.filter(
			(section) =>
				attribute(section, 'N') === name &&
				!deleted(section) &&
				// The route of a connector is its first path.
				(name !== 'Geometry' || isFirstPath(section)),
		)
		.flatMap((section) =>
			children(section, 'Row').map((row, position) => ({
				row,
				index: attribute(row, 'IX') === undefined ? position : Number(attribute(row, 'IX')),
			})),
		);

/** The effective rows of a section by zero-based IX: master cells with local overrides merged in. */
export function effectiveRows(shape: Element, section: string): Map<number, Map<string, Element>> {
	const rows = new Map<number, Map<string, Element>>();
	const gone = new Set<number>();
	for (const source of [templates.get(shape), shape])
		for (const { row, index } of sectionRows(source, section)) {
			if (deleted(row)) {
				gone.add(index);
				continue;
			}
			gone.delete(index);
			const merged = rows.get(index) ?? new Map<string, Element>();
			for (const [name, node] of cellMap(row)) if (node.hasAttribute('V')) merged.set(name, node);
			rows.set(index, merged);
		}
	for (const index of gone) rows.delete(index);
	return rows;
}

const END_CELLS = ['BeginX', 'BeginY', 'EndX', 'EndY'] as const;
const normal = (source: string | undefined) =>
	executableCellFormula(source)?.replace(/\s+/g, '').toLowerCase();

const ORIENTATION = ['Angle', 'FlipX', 'FlipY'] as const;
/** A cached zero alone is insufficient if a formula can rotate or flip the next route. */
const neutral = (name: (typeof ORIENTATION)[number], node: Element | undefined): boolean => {
	if (!node) return true;
	if (node.hasAttribute('E') || Number(attribute(node, 'V') ?? '0') !== 0) return false;
	const formula = normal(attribute(node, 'F'));
	const zeros = name === 'Angle' ? ['0', '0da', '0deg', '0rad'] : ['0', 'false'];
	return !formula || zeros.some((zero) => formula === zero || formula === `guard(${zero})`);
};
/** The text pin cells of the stock master, which owns a TextPosition control. */
const CONTROLLED_TEXT_PIN: readonly (readonly [string, readonly string[]])[] = [
	['TxtPinX', ['setatref(controls.textposition)']],
	['TxtPinY', ['setatref(controls.textposition.y)']],
];
const textPositionRows = (template: Element) =>
	children(template, 'Section')
		.filter((item) => attribute(item, 'N') === 'Control')
		.flatMap((item) => children(item, 'Row'))
		.filter((row) => attribute(row, 'N') === 'TextPosition');
/**
 * The Dynamic connector of the Organization Chart stencil keeps its text pin as plain values and
 * has no TextPosition control; its text stays where Visio put it until the connector is laid out.
 */
export const hasTextPositionControl = (template: Element): boolean =>
	textPositionRows(template).length > 0;
/**
 * The size Visio gives the box of a connector across a run whose ends are level or plumb, as a
 * guarded constant: 0.25 in, or 0.2 in or 5 mm in a metric drawing, times the drawing scale. The
 * constant is negative when the end lies a little below, or to the left of, the begin.
 */
export function flatConnectorSize(node: Element | undefined): number | undefined {
	if (!node || node.hasAttribute('E')) return undefined;
	const formula = /^guard\((-?)\d+(?:\.\d*)?(?:dl|in|mm|cm)?\)$/.exec(
		normal(attribute(node, 'F')) ?? '',
	);
	if (!formula) return undefined;
	const size = Number(attribute(node, 'V')) * (formula[1] ? -1 : 1);
	return size > 0 && size < 1e4 ? size : undefined;
}

/** Local forms of the cells Visio rewrites when it lays the connector out. */
const TRANSFORM: readonly ConnectorTransformCell[] = [
	'PinX',
	'PinY',
	'LocPinX',
	'LocPinY',
	'Width',
	'Height',
];

/**
 * How many rows a master may draw besides its route. Every connector of it recalculates them all
 * when it is laid out, so a small file must not hold thousands.
 */
const FURTHER_ROWS = 400;

function withinPathLimit(paths: readonly Element[]): boolean {
	let rows = 0;
	for (const path of paths) {
		rows += 1 + children(path, 'Row').length;
		if (rows > FURTHER_ROWS) return false;
	}
	return true;
}

const routable = (cells: ReadonlyMap<string, Element>) =>
	Number(attribute(cells.get('ObjType'), 'V')) === 2;

export function isDynamicConnectorMaster(template: Element): boolean {
	const cells = cellMap(template);
	const formula = (name: string) => attribute(cells.get(name), 'F');
	return (
		followsConnectorEnds(formula) &&
		matchesConnectorTransform('LocPinX', formula('LocPinX')) &&
		matchesConnectorTransform('LocPinY', formula('LocPinY')) &&
		ORIENTATION.every((name) => neutral(name, cells.get(name))) &&
		(hasTextPositionControl(template) ||
			[
				['TxtPinX', 'width*0.5'],
				['TxtPinY', 'height*0.5'],
			].every(([name, expected]) => {
				const source = normal(formula(name!));
				// A guarded pin stays where its formula puts it.
				return !source || source === expected || source.startsWith('guard(');
			})) &&
		drawsRoute(template, false)
	);
}

/**
 * A routable master (ObjType 2) with a transform of its own. Visio lays its connectors out like those
 * of the Dynamic connector: the width, the height and the first path are replaced, and so is every
 * other cell of the transform that is not guarded (`guardedTransform`).
 */
export const isRoutedConnectorMaster = (template: Element): boolean =>
	routable(cellMap(template)) && !isDynamicConnectorMaster(template) && drawsRoute(template, true);

/**
 * The cells that a routable master guards against Visio's layout. They keep their formulas, even
 * when those draw the line away from its ends (`routable-masters-native.json`).
 */
export function guardedTransform(template: Element): ReadonlySet<string> {
	const cells = cellMap(template);
	return new Set(
		[...TRANSFORM, ...ORIENTATION].filter((name) => {
			if (name === 'Width' || name === 'Height') return false;
			const formula = attribute(cells.get(name), 'F');
			return normal(formula)?.startsWith('guard(') && !isStockCell(name, cells.get(name));
		}),
	);
}
/** Whether a cell of a master is what the Dynamic connector has in its place. */
export const isStockCell = (
	name: ConnectorTransformCell | (typeof ORIENTATION)[number],
	node: Element | undefined,
): boolean =>
	name === 'Angle' || name === 'FlipX' || name === 'FlipY'
		? neutral(name, node)
		: matchesConnectorTransform(name, attribute(node, 'F'));

/** Whether a route can take the place of the first path of a master that has two ends. */
function drawsRoute(
	template: Element,
	/** Points of the first path with any formula: the route replaces them. */
	anyPoint: boolean,
): boolean {
	const cells = cellMap(template);
	if (!END_CELLS.every((name) => cells.has(name))) return false;
	if (
		hasTextPositionControl(template) &&
		!CONTROLLED_TEXT_PIN.every(([name, forms]) =>
			forms.includes(normal(attribute(cells.get(name), 'F')) ?? ''),
		)
	)
		return false;
	const paths = children(template, 'Section').filter((node) => attribute(node, 'N') === 'Geometry');
	const geometry = paths.filter(isFirstPath);
	if (geometry.length !== 1 || paths.some(deleted)) return false;
	// Visio routes what is routable (ObjType 2), whatever else the master draws.
	if (paths.length > 1 && !routable(cells)) return false;
	if (paths.length > 1 && !withinPathLimit(paths)) return false;
	const rows = children(geometry[0]!, 'Row');
	// A routable master can describe the unit diagonal in relative coordinates. Its
	// instances override those rows with the absolute bends of their saved routes.
	const relative = attribute(rows[0], 'T') === 'RelMoveTo';
	if (relative && (rows.length !== 2 || !routable(cells))) return false;
	if (
		!rows.length ||
		(!relative && attribute(rows[0]!, 'T') !== 'MoveTo') ||
		rows.some(
			(row, index) =>
				attribute(row, 'IX') !== String(index + 1) ||
				deleted(row) ||
				(index > 0 && attribute(row, 'T') !== (relative ? 'RelLineTo' : 'LineTo')) ||
				(relative &&
					['X', 'Y'].some((axis) => {
						const node = cellMap(row).get(axis);
						return (
							!node ||
							node.hasAttribute('E') ||
							!!normal(attribute(node, 'F')) ||
							Number(attribute(node, 'V')) !== index
						);
					})) ||
				children(row, 'Cell').some((cell) => {
					const formula = normal(attribute(cell, 'F'));
					if (!formula || anyPoint) return false;
					const dimension =
						attribute(cell, 'N') === 'X'
							? 'width'
							: attribute(cell, 'N') === 'Y'
								? 'height'
								: undefined;
					return !dimension || ![dimension, `${dimension}*0`, `${dimension}*1`].includes(formula);
				}),
		)
	)
		return false;
	const control = textPositionRows(template);
	if (!control.length)
		return !children(template, 'Section').some((node) => attribute(node, 'N') === 'Control');
	if (control.length !== 1) return false;
	const position = cellMap(control[0]!);
	return (
		normal(attribute(position.get('XDyn'), 'F')) === 'controls.textposition' &&
		normal(attribute(position.get('YDyn'), 'F')) === 'controls.textposition.y'
	);
}

/** A registered stencil instance of a 1-D master (a connector or line from a stencil). */
export function isStencilConnector(shape: Element | undefined): boolean {
	const template = stencilTemplate(shape);
	if (!template) return false;
	const cells = cellMap(template);
	return END_CELLS.some((name) => cells.has(name));
}

export const STENCIL_CONNECTOR_FORM =
	"This connector comes from a stencil and is not built like Visio's Dynamic connector, so it cannot be rerouted here; it and the shapes glued to it cannot be moved or resized.";

/**
 * Prove a stencil connector is an instance of Visio's Dynamic connector whose local cells are
 * the ones Visio writes when it lays the connector out, so writing that form again loses nothing.
 */
export function proveStencilConnector(shape: Element): Element {
	const template = stencilTemplate(shape);
	const refuse = (): never => fail('UNSUPPORTED_GEOMETRY_EDIT', STENCIL_CONNECTOR_FORM);
	if (!template) return refuse();
	const routed = isRoutedConnectorMaster(template);
	if (!routed && !isDynamicConnectorMaster(template)) return refuse();
	// One whose own ObjType takes it out of Visio's routing is not laid out there.
	if (routed && !routable(effectiveCells(shape))) return refuse();
	const local = cellMap(shape);
	const plainText = !hasTextPositionControl(template);
	for (const name of ORIENTATION) {
		const node = local.get(name);
		if (routed && node && !node.hasAttribute('E') && attribute(node, 'F') === 'Inh') continue;
		if (!neutral(name, node)) refuse();
	}
	for (const name of TRANSFORM) {
		const node = local.get(name);
		if (!node) continue;
		const source = attribute(node, 'F');
		if (node.hasAttribute('E')) refuse();
		if (source === 'Inh' || matchesConnectorTransform(name, source)) continue;
		if ((name === 'Width' || name === 'Height') && flatConnectorSize(node)) continue;
		refuse();
	}
	// Without a text control the text pin is a plain value, local or inherited.
	for (const name of ['TxtPinX', 'TxtPinY']) {
		const node = local.get(name);
		if (!node) continue;
		const source = attribute(node, 'F');
		if (node.hasAttribute('E') || (source !== 'Inh' && (!plainText || normal(source)))) refuse();
	}
	for (const section of children(shape, 'Section')) {
		const name = attribute(section, 'N');
		if (name === 'Geometry') {
			if (deleted(section) || (!isFirstPath(section) && !hasFurtherPaths(template))) refuse();
			// Section cells (NoFill, NoShow) may be local; rows are rewritten.
		} else if (name === 'Control') {
			for (const row of children(section, 'Row'))
				if (attribute(row, 'N') !== 'TextPosition' || deleted(row)) refuse();
		}
	}
	return template;
}

/** A stencil connector's route: Visio's Dynamic connector is right-angle unless its cells say otherwise. */
export function stencilConnectorRoute(shape: Element): VisioConnectorRoute {
	const cells = effectiveCells(shape);
	if (effectiveNumber(cells, 'ConLineRouteExt', 0) === 2) return 'curved';
	return effectiveNumber(cells, 'ShapeRouteStyle', 0) === 16 ? 'straight' : 'right-angle';
}
