// The presentation points of a diagram data part, as the writers that bind drawing shapes see them.
import { NS, children, first, parseXml, type XmlDocument, type XmlElement } from '../../xml/index';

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
	/** Appends a presentation point and the edge that ties it to the point it presents. */
	add(point: NewPresentationPoint, createModelId: () => string): void;
	/** Adds the `presOf` edge from `owner`; false when the file already has it. */
	present(owner: string, id: string, createModelId: () => string): boolean;
}

/** Reads the presentation points of `dataXml`; `undefined` without a point or connection list. */
export function readPresentationTree(dataXml: string): PresentationTree | undefined {
	const doc = parseXml(dataXml);
	const root = doc.documentElement;
	const points = first(root, 'ptLst', NS.dgm);
	const connections = first(root, 'cxnLst', NS.dgm);
	if (!points || !connections) return undefined;
	const ids = new Set<string>();
	const presentations: PresentationPoint[] = [];
	const transitions: PresentationTree['transitions'] = new Map();
	const presented = new Set<string>();
	let docId: string | undefined;
	let presId = '';
	for (const edge of children(connections, 'cxn', NS.dgm)) {
		presId ||= edge.getAttribute('presId') ?? '';
		const node = edge.getAttribute('destId');
		const type = edge.getAttribute('type') || 'parOf';
		if (node && type === 'parOf')
			transitions.set(node, {
				parTrans: edge.getAttribute('parTransId') ?? undefined,
				sibTrans: edge.getAttribute('sibTransId') ?? undefined,
			});
		else if (type === 'presOf') presented.add(`${edge.getAttribute('srcId')}|${node}`);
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
	return {
		doc,
		ids,
		docId,
		presentations,
		transitions,
		present,
		add(point, createModelId) {
			const element = append(points, 'dgm:pt', { modelId: point.id, type: 'pres' });
			append(element, 'dgm:prSet', {
				...(point.owner ? { presAssocID: point.owner } : {}),
				presName: point.role,
				...(point.styleLabel ? { presStyleLbl: point.styleLabel } : {}),
				presStyleIdx: String(point.index),
				presStyleCnt: String(point.count),
			});
			append(element, 'dgm:spPr', {});
			ids.add(point.id);
			if (point.owner && !point.unlinked) present(point.owner, point.id, createModelId);
		},
	};
}
