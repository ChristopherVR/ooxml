/**
 * The presentation points of a drawing's connector lines. A line presents the `parTrans` transition
 * of the connection it draws (ECMA-376 Part 1, 21.4.3), so its `dsp:sp` takes the id of a point
 * associated with that transition instead of one of a node.
 */
import { NS, buildXml, first } from '../../xml/index';
import { readPresentationTree, type PresentationPoint } from './presentation-tree';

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
	const tree = readPresentationTree(dataXml);
	if (!tree) return { dataXml, ids: lines.map(() => undefined) };
	const known = new Map<string, string>();
	/** The line's point of each transition, whichever layout node drew it. */
	const linePoints = new Map<string, PresentationPoint>();
	for (const point of tree.presentations) {
		known.set(`${point.owner}|${point.role}`, point.id);
		if (point.styleLabel.startsWith('parChTrans')) linePoints.set(point.owner, point);
	}
	let changed = false;
	const ids = lines.map((line, index) => {
		const transition = tree.transitions.get(line.nodeId)?.parTrans;
		if (!transition || !tree.ids.has(transition)) return undefined;
		const reused = line.id ? undefined : known.get(`${transition}|${line.role}`);
		if (reused) return reused;
		const earlier = line.id ? undefined : linePoints.get(transition);
		if (earlier) {
			first(earlier.element, 'prSet', NS.dgm)?.setAttribute('presName', line.role);
			changed = true;
			return earlier.id;
		}
		const id = line.id ?? createModelId();
		changed = true;
		tree.add(
			{
				id,
				owner: transition,
				role: line.role,
				styleLabel: line.styleLabel ?? 'parChTrans1D1',
				index,
				count: lines.length,
			},
			createModelId,
		);
		return id;
	});
	return { dataXml: changed ? buildXml(tree.doc) : dataXml, ids };
}
