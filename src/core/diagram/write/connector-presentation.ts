/**
 * The presentation points of a drawing's connector lines. A line presents the `parTrans` transition
 * of the connection it draws (ECMA-376 Part 1, 21.4.3), so its `dsp:sp` takes the id of a point
 * associated with that transition instead of one of a node.
 */
import { NS, buildXml, children, first, parseXml, type XmlElement } from '../../xml/index';

/** A line of the drawing: the data node it leads to and the layout node that draws it. */
export interface ConnectorPresentation {
	nodeId: string;
	role: string;
	styleLabel?: string | undefined;
	/** The id the drawing already uses for the line; without one, a point it has is reused. */
	id?: string | undefined;
}

/**
 * Finds or adds the presentation point of each line. `ids` follows the order of `lines`; a line
 * whose connection names no transition gets `undefined` and cannot be bound. A transition whose line
 * another branch of the layout drew before (a chart turned right to left) keeps that point under the
 * name of the layout node that draws it now, so it never has two.
 */
export function withConnectorPresentations(
	dataXml: string,
	lines: readonly ConnectorPresentation[],
	createModelId: () => string,
): { dataXml: string; ids: (string | undefined)[] } {
	if (lines.length === 0) return { dataXml, ids: [] };
	const doc = parseXml(dataXml);
	const root = doc.documentElement;
	const points = first(root, 'ptLst', NS.dgm);
	const connections = first(root, 'cxnLst', NS.dgm);
	if (!points || !connections) return { dataXml, ids: lines.map(() => undefined) };
	const transitions = new Map<string, string>();
	let presId = '';
	for (const edge of children(connections, 'cxn', NS.dgm)) {
		presId ||= edge.getAttribute('presId') ?? '';
		const transition = edge.getAttribute('parTransId');
		const node = edge.getAttribute('destId');
		const type = edge.getAttribute('type') || 'parOf';
		if (transition && node && type === 'parOf') transitions.set(node, transition);
	}
	const present = new Set<string>();
	const known = new Map<string, string>();
	/** The line's point of each transition, whichever layout node drew it. */
	const linePoints = new Map<string, XmlElement>();
	for (const point of children(points, 'pt', NS.dgm)) {
		const id = point.getAttribute('modelId');
		if (!id) continue;
		present.add(id);
		const set = first(point, 'prSet', NS.dgm);
		if (point.getAttribute('type') === 'pres') {
			const owner = set?.getAttribute('presAssocID') ?? '';
			known.set(`${owner}|${set?.getAttribute('presName')}`, id);
			if (set?.getAttribute('presStyleLbl')?.startsWith('parChTrans')) linePoints.set(owner, point);
		} else if (point.getAttribute('type') === 'doc') presId ||= set?.getAttribute('loTypeId') ?? '';
	}
	const add = (parent: XmlElement, name: string, attributes: Record<string, string>) => {
		const element = doc.createElementNS(NS.dgm, name);
		for (const [key, value] of Object.entries(attributes)) element.setAttribute(key, value);
		parent.appendChild(element);
		return element;
	};
	let changed = false;
	const ids = lines.map((line, index) => {
		const transition = transitions.get(line.nodeId);
		if (!transition || !present.has(transition)) return undefined;
		const reused = line.id ? undefined : known.get(`${transition}|${line.role}`);
		if (reused) return reused;
		const earlier = line.id ? undefined : linePoints.get(transition);
		if (earlier) {
			first(earlier, 'prSet', NS.dgm)?.setAttribute('presName', line.role);
			changed = true;
			return earlier.getAttribute('modelId') ?? undefined;
		}
		const id = line.id ?? createModelId();
		changed = true;
		const point = add(points, 'dgm:pt', { modelId: id, type: 'pres' });
		add(point, 'dgm:prSet', {
			presAssocID: transition,
			presName: line.role,
			presStyleLbl: line.styleLabel ?? 'parChTrans1D1',
			presStyleIdx: String(index),
			presStyleCnt: String(lines.length),
		});
		add(point, 'dgm:spPr', {});
		add(connections, 'dgm:cxn', {
			modelId: createModelId(),
			type: 'presOf',
			srcId: transition,
			destId: id,
			srcOrd: '0',
			destOrd: '0',
			presId,
		});
		return id;
	});
	return { dataXml: changed ? buildXml(doc) : dataXml, ids };
}
