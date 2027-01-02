import type { VisioRouteBox, VisioRoutePoint } from './connector-route';
import type {
	VisioConnectorSpacing,
	VisioSpacedConnector,
	VisioSpacedRoute,
} from './connector-spacing';
import type { VisioEdit } from './edit-commands';
import { connectRows, type ConnectorGlue } from './edit-connector';
import { cells, numeric } from './edit-geometry-cells';
import { isLineSheet } from './edit-geometry-admission';
import { effectiveCells, isStencilConnector } from './edit-stencil-connector';
import { stencilPath } from './edit-stencil-path';
import type { VisioPackage } from './package';
import { related, visioXml } from './parts';
import { attribute, children, readCells } from './sheet';
import { readVisioPageLayout } from './page-layout';
import { hasRouting, prepareRouting, routing } from './routing-code';

/** Each page root's spacing policy, read from its PageSheet before the edits run. */
const policies = new WeakMap<Element, VisioConnectorSpacing>();

/**
 * Read Page Setup > Layout and Routing's style, Separate, Overlap and spacing cells of every page
 * being edited, so connectors routed in this transaction are spaced apart as Visio spaces them.
 * Pages that store none of the cells take Visio's defaults. Nothing is read, and the routing code is
 * not loaded, for pages that have no connector and get none.
 */
export async function registerConnectorSpacing(
	pkg: VisioPackage,
	roots: ReadonlyMap<string, Element>,
	commands: readonly VisioEdit[],
	check: () => void,
): Promise<void> {
	await prepareRouting(roots.values(), commands);
	if (!hasRouting()) return;
	const documentPart = await related(pkg, '', 'document');
	const pagesPart = documentPart && (await related(pkg, documentPart, 'pages'));
	if (!pagesPart) return;
	const list = await visioXml(pkg, pagesPart, 'Pages');
	for (const page of children(list, 'Page')) {
		check();
		const root = roots.get(attribute(page, 'ID') ?? '');
		if (!root) continue;
		const sheet = children(page, 'PageSheet')[0];
		const layout = sheet ? readVisioPageLayout(readCells(sheet)) : undefined;
		policies.set(root, routing().visioConnectorSpacing(layout));
	}
	await routing().registerBends(pkg, documentPart, list, roots, commands, check);
}

/** A copy of a page keeps the page's spacing policy. */
export function copyConnectorSpacing(from: Element, to: Element): void {
	const policy = policies.get(from);
	if (policy) policies.set(to, policy);
}

/** A connector's drawn route in page coordinates, or undefined when it is not a plain polyline. */
function drawnRoute(shape: Element): VisioRoutePoint[] | undefined {
	const local = isStencilConnector(shape) ? effectiveCells(shape) : cells(shape);
	if (!isLineSheet(local)) return undefined;
	if (numeric(local.get('Angle'), 0) !== 0 || numeric(local.get('FlipX'), 0) !== 0)
		return undefined;
	if (numeric(local.get('FlipY'), 0) !== 0) return undefined;
	const originX = numeric(local.get('PinX'), NaN) - numeric(local.get('LocPinX'), NaN),
		originY = numeric(local.get('PinY'), NaN) - numeric(local.get('LocPinY'), NaN);
	if (!Number.isFinite(originX) || !Number.isFinite(originY)) return undefined;
	if (isStencilConnector(shape))
		return stencilPath(shape)?.map(({ x, y }) => ({ x: originX + x, y: originY + y }));
	const sections = children(shape, 'Section').filter((node) => attribute(node, 'N') === 'Geometry');
	if (sections.length !== 1) return undefined;
	const points: VisioRoutePoint[] = [];
	for (const row of children(sections[0], 'Row')) {
		const type = attribute(row, 'T');
		if (type !== 'MoveTo' && type !== 'LineTo') return undefined;
		const value = (name: string) =>
			Number(
				attribute(
					children(row, 'Cell').find((cell) => attribute(cell, 'N') === name),
					'V',
				),
			);
		const x = value('X'),
			y = value('Y');
		if (!Number.isFinite(x) || !Number.isFinite(y)) return undefined;
		points.push({ x: originX + x, y: originY + y });
	}
	return points.length >= 2 ? points : undefined;
}

/**
 * Connectors of a page that this edit still lays out again. They are not in the way of the ones
 * before them: Visio, too, gives the lines of a moved shape their places in order.
 */
const waiting = new WeakMap<Element, Set<Element>>();
/** Lay the `connectors` of a page out one after the other. */
export function layOutInOrder(
	root: Element,
	connectors: readonly ConnectorGlue[],
	layOut: (connector: ConnectorGlue) => void,
): void {
	const shapes = new Set(connectors.map((connector) => connector.shape));
	// In the order of the page, which is not the one Visio saves the Connect records in.
	const place = new Map<Element, number>();
	if (connectors.length > 1)
		for (const [index, shape] of Array.from(root.getElementsByTagName('Shape')).entries())
			if (shapes.has(shape)) place.set(shape, index);
	const ordered = [...connectors].sort(
		(one, other) => (place.get(one.shape) ?? 0) - (place.get(other.shape) ?? 0),
	);
	waiting.set(root, shapes);
	try {
		for (const connector of ordered) {
			shapes.delete(connector.shape);
			layOut(connector);
		}
	} finally {
		waiting.delete(root);
	}
}

/** The other connectors on the page with the shapes they are glued to. */
function pageRoutes(root: Element, except: Element): VisioSpacedRoute[] {
	const glued = new Map<string, Set<string>>();
	for (const row of connectRows(root)) {
		const from = attribute(row, 'FromSheet') ?? '';
		if (!/^(Begin|End)X$/.test(attribute(row, 'FromCell') ?? '')) continue;
		const set = glued.get(from) ?? new Set<string>();
		set.add(attribute(row, 'ToSheet') ?? '');
		glued.set(from, set);
	}
	const routes: VisioSpacedRoute[] = [];
	for (const shape of children(children(root, 'Shapes')[0], 'Shape')) {
		if (shape === except || waiting.get(root)?.has(shape)) continue;
		const local = isStencilConnector(shape) ? effectiveCells(shape) : cells(shape);
		if (numeric(local.get('ObjType'), 0) !== 2) continue;
		const points = drawnRoute(shape);
		if (points)
			routes.push({ points, targets: glued.get(attribute(shape, 'ID') ?? '') ?? new Set() });
	}
	return routes;
}

/** The routing style in effect on a connector: its own, or its page's. */
export function routingStyle(root: Element, shape: Element): number {
	const own = isStencilConnector(shape) ? effectiveCells(shape) : cells(shape);
	return numeric(own.get('ShapeRouteStyle'), 0) || (policies.get(root)?.style ?? 0);
}

/**
 * Space a right-angle connector's route apart from the connectors it would lie on (see
 * `spaceVisioRoute`), with the page's registered policy; unregistered pages are unchanged.
 */
export function spaceConnectorRoute(
	root: Element,
	glue: ConnectorGlue,
	vertices: readonly VisioRoutePoint[],
	obstacles: readonly VisioRouteBox[],
	connector: Omit<VisioSpacedConnector, 'targets' | 'style'>,
): VisioRoutePoint[] {
	const policy = policies.get(root);
	if (!policy) return [...vertices];
	const targets = new Set(
		[glue.ends.begin?.target, glue.ends.end?.target].filter(
			(target): target is string => target !== undefined,
		),
	);
	return routing().spaceVisioRoute(
		vertices,
		{ ...connector, targets, style: routingStyle(root, glue.shape) },
		pageRoutes(root, glue.shape),
		policy,
		obstacles,
	);
}
