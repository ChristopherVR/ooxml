// The presentation points of a diagram data part, as the writers that bind drawing shapes see them.
import { NS, children, first, parseXml, type XmlDocument, type XmlElement } from '../../xml/index';

/**
 * The name of the root {@link PresentationTree.restart} puts in place of the layout's. No layout has
 * a node of this name.
 */
export const STAND_IN_ROOT = 'relayout';

export interface PresentationPoint {
	element: XmlElement;
	id: string;
	/** The data point it was laid out for (`presAssocID`). */
	owner: string;
	/** The layout node that made it (`presName`). */
	role: string;
	styleLabel: string;
}

export interface NewPresentationPoint {
	id: string;
	/** The data point it presents; none is written for a point that presents nothing. */
	owner?: string | undefined;
	role: string;
	styleLabel?: string | undefined;
	index: number;
	count: number;
	/** Leaves out the `presOf` edge: the document point presents no text. */
	unlinked?: boolean | undefined;
}

export interface PresentationTree {
	doc: XmlDocument;
	/** The model id of every point. */
	ids: Set<string>;
	docId: string | undefined;
	presentations: PresentationPoint[];
	/** The transitions of each node's `parOf` edge, in file order. */
	transitions: Map<string, { parTrans?: string | undefined; sibTrans?: string | undefined }>;
	/**
	 * Appends a presentation point and the edge that ties it to the point it presents. Where the
	 * layout would put it is not known, so the tree restarts with it.
	 */
	add(point: NewPresentationPoint, createModelId: () => string): void;
	/**
	 * Hangs the tree under a stand-in root, so that Office makes it anew from the nodes when it
	 * next lays the diagram out. It would otherwise lay out the tree it finds, and a diagram that is
	 * only resized would go back to the order and the parents its nodes had before the edit. The
	 * layout's own root stays for its settings (the direction), and every other point keeps the
	 * manual size and place of its shape. A point without a place gets one. False when nothing changed.
	 */
	restart(createModelId: () => string): boolean;
	/** Whether a point other than a root hangs nowhere, as in a part this library made. */
	hasUnplaced(): boolean;
	/**
	 * Removes the `presOf` edges to a point from nodes that are neither above nor below the node it
	 * was laid out for: they showed their text there before they moved. False when there are none.
	 */
	release(id: string): boolean;
	/** Adds the `presOf` edge from `owner`; false when the file already has it. */
	present(owner: string, id: string, createModelId: () => string): boolean;
}

/** The nodes under each node, in order: what a layout makes its presentation tree from. */
export function diagramStructure(dataXml: string | XmlDocument): string {
	const doc = typeof dataXml === 'string' ? parseXml(dataXml) : dataXml;
	const connections = first(doc.documentElement, 'cxnLst', NS.dgm);
	const under = new Map<string, { node: string; order: number }[]>();
	for (const edge of connections ? children(connections, 'cxn', NS.dgm) : []) {
		if ((edge.getAttribute('type') || 'parOf') !== 'parOf') continue;
		const parent = edge.getAttribute('srcId') ?? '';
		const child = {
			node: edge.getAttribute('destId') ?? '',
			order: Number(edge.getAttribute('srcOrd')) || 0,
		};
		const siblings = under.get(parent);
		if (siblings) siblings.push(child);
		else under.set(parent, [child]);
	}
	return [...under]
		.map(([parent, nodes]) =>
			[parent, ...nodes.sort((a, b) => a.order - b.order).map(({ node }) => node)].join(' '),
		)
		.sort()
		.join('\n');
}

/** Reads the presentation points of `dataXml`; `undefined` without a point or connection list. */
export function readPresentationTree(dataXml: string | XmlDocument): PresentationTree | undefined {
	const doc = typeof dataXml === 'string' ? parseXml(dataXml) : dataXml;
	const root = doc.documentElement;
	const points = first(root, 'ptLst', NS.dgm);
	const connections = first(root, 'cxnLst', NS.dgm);
	if (!points || !connections) return undefined;
	const ids = new Set<string>();
	const presentations: PresentationPoint[] = [];
	const transitions: PresentationTree['transitions'] = new Map();
	const presented = new Set<string>();
	/** The edges that end at each presentation point: what it shows, and that it has a place. */
	const shown = new Map<string, XmlElement[]>();
	const placed = new Set<string>();
	const parents = new Map<string, string>();
	const nextOrder = new Map<string, number>();
	let docId: string | undefined;
	let presId = '';
	for (const edge of children(connections, 'cxn', NS.dgm)) {
		presId ||= edge.getAttribute('presId') ?? '';
		const node = edge.getAttribute('destId');
		const type = edge.getAttribute('type') || 'parOf';
		const source = edge.getAttribute('srcId') ?? '';
		if (!node) continue;
		if (type === 'parOf') {
			parents.set(node, source);
			transitions.set(node, {
				parTrans: edge.getAttribute('parTransId') ?? undefined,
				sibTrans: edge.getAttribute('sibTransId') ?? undefined,
			});
		} else if (type === 'presOf') {
			presented.add(`${source}|${node}`);
			const edges = shown.get(node);
			if (edges) edges.push(edge);
			else shown.set(node, [edge]);
		} else if (type === 'presParOf') {
			placed.add(node);
			const order = Number(edge.getAttribute('srcOrd')) + 1 || 0;
			nextOrder.set(source, Math.max(nextOrder.get(source) ?? 0, order));
		}
	}
	for (const element of children(points, 'pt', NS.dgm)) {
		const id = element.getAttribute('modelId');
		if (!id) continue;
		ids.add(id);
		const set = first(element, 'prSet', NS.dgm);
		if (element.getAttribute('type') === 'pres')
			presentations.push({
				element,
				id,
				owner: set?.getAttribute('presAssocID') ?? '',
				role: set?.getAttribute('presName') ?? '',
				styleLabel: set?.getAttribute('presStyleLbl') ?? '',
			});
		else if (element.getAttribute('type') === 'doc') {
			docId = id;
			presId ||= set?.getAttribute('loTypeId') ?? '';
		}
	}
	const append = (parent: XmlElement, name: string, attributes: Record<string, string>) => {
		const element = doc.createElementNS(NS.dgm, name);
		for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
		parent.appendChild(element);
		return element;
	};
	const present: PresentationTree['present'] = (owner, id, createModelId) => {
		const key = `${owner}|${id}`;
		if (presented.has(key)) return false;
		presented.add(key);
		append(connections, 'dgm:cxn', {
			modelId: createModelId(),
			type: 'presOf',
			srcId: owner,
			destId: id,
			srcOrd: '0',
			destOrd: '0',
			presId,
		});
		return true;
	};
	const addPoint = (id: string, attributes: Record<string, string>) => {
		const element = append(points, 'dgm:pt', { modelId: id, type: 'pres' });
		append(element, 'dgm:prSet', attributes);
		append(element, 'dgm:spPr', {});
		ids.add(id);
	};
	const roots = presentations.filter(({ id, owner }) => owner === docId && !placed.has(id));
	const standIn = roots.find(({ role }) => role === STAND_IN_ROOT)?.id;
	let rootId = standIn ?? roots[0]?.id;
	let restarted = standIn !== undefined;
	const hang = (id: string, under: string, createModelId: () => string) => {
		const order = nextOrder.get(under) ?? 0;
		nextOrder.set(under, order + 1);
		placed.add(id);
		append(connections, 'dgm:cxn', {
			modelId: createModelId(),
			type: 'presParOf',
			srcId: under,
			destId: id,
			srcOrd: String(order),
			destOrd: '0',
			presId,
		});
	};
	const unplaced = () =>
		presentations.filter(({ id, owner }) => owner !== docId && !placed.has(id));
	/** The points of a generated part have no place yet, and a tree holds all or none. */
	const placeAll = (createModelId: () => string): boolean => {
		const points = rootId ? unplaced() : [];
		for (const { id } of points) hang(id, rootId!, createModelId);
		return points.length > 0;
	};
	const restart = (createModelId: () => string): string => {
		if (rootId && restarted) return rootId;
		const replaced = rootId;
		const root = createModelId();
		addPoint(root, { presAssocID: docId!, presName: STAND_IN_ROOT, presStyleCnt: '0' });
		if (replaced) {
			nextOrder.set(root, nextOrder.get(replaced) ?? 0);
			for (const edge of children(connections, 'cxn', NS.dgm))
				if (edge.getAttribute('type') === 'presParOf' && edge.getAttribute('srcId') === replaced)
					edge.setAttribute('srcId', root);
		}
		rootId = root;
		restarted = true;
		placeAll(createModelId);
		return root;
	};
	/** Whether `above` is `node` or one of the nodes over it. */
	const isUnder = (node: string, above: string): boolean => {
		const seen = new Set<string>();
		for (let at: string | undefined = node; at && !seen.has(at); at = parents.get(at)) {
			if (at === above) return true;
			seen.add(at);
		}
		return false;
	};
	const owners = new Map(presentations.map(({ id, owner }) => [id, owner]));
	const release: PresentationTree['release'] = (id) => {
		const owner = owners.get(id);
		if (!owner || !parents.has(owner)) return false;
		const stale = (shown.get(id) ?? []).filter((edge) => {
			const source = edge.getAttribute('srcId') ?? '';
			return parents.has(source) && !isUnder(source, owner) && !isUnder(owner, source);
		});
		for (const edge of stale) {
			connections.removeChild(edge);
			presented.delete(`${edge.getAttribute('srcId')}|${id}`);
		}
		if (stale.length > 0)
			shown.set(
				id,
				shown.get(id)!.filter((edge) => !stale.includes(edge)),
			);
		return stale.length > 0;
	};
	return {
		doc,
		ids,
		docId,
		presentations,
		transitions,
		present,
		restart: (createModelId) => {
			if (!rootId) return false;
			if (restarted) return placeAll(createModelId);
			restart(createModelId);
			return true;
		},
		hasUnplaced: () => unplaced().length > 0,
		release,
		add(point, createModelId) {
			addPoint(point.id, {
				...(point.owner ? { presAssocID: point.owner } : {}),
				presName: point.role,
				...(point.styleLabel ? { presStyleLbl: point.styleLabel } : {}),
				presStyleIdx: String(point.index),
				presStyleCnt: String(point.count),
			});
			// PowerPoint cannot select a shape without text whose point has no place and no `presOf`.
			if (docId) hang(point.id, restart(createModelId), createModelId);
			if (point.owner && !point.unlinked) present(point.owner, point.id, createModelId);
		},
	};
}
