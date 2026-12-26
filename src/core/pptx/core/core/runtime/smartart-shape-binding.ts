import { withConnectorPresentations } from '../../../../diagram/write/connector-presentation';
import { diagramStructure } from '../../../../diagram/write/presentation-tree';
import {
	withShapePresentations,
	type ShapePresentation,
} from '../../../../diagram/write/shape-presentation';
import type { PptxSmartArtDrawingShape, PptxSmartArtNode } from '../../types';

export interface BoundSmartArtShapes {
	dataXml: string;
	/** The presentation point of each shape, in order; `undefined` for one that cannot have any. */
	ids: (string | undefined)[];
}

/**
 * Gives every shape of a drawing its own presentation point in the data part. `pointOf` turns a
 * node id of the model into the id of its point, for a diagram whose nodes are renamed on save.
 * `sourceXml` is the data part before the edit: when its nodes were in other places, the
 * presentation tree is made anew.
 */
export function bindSmartArtDrawingShapes(
	dataXml: string,
	shapes: readonly PptxSmartArtDrawingShape[],
	nodes: readonly PptxSmartArtNode[],
	createModelId: () => string,
	pointOf: (nodeId: string) => string = (nodeId) => nodeId,
	sourceXml?: string,
): BoundSmartArtShapes {
	const lines = shapes.flatMap(({ connector, styleLabel }) =>
		connector ? [{ ...connector, nodeId: pointOf(connector.nodeId), styleLabel }] : [],
	);
	const drawn = withConnectorPresentations(dataXml, lines, createModelId);
	const items = shapes.filter((shape) => !shape.connector);
	const bound = withShapePresentations(
		drawn.dataXml,
		presentationsOf(items, nodes, pointOf),
		createModelId,
		drawn.ids,
		sourceXml !== undefined && diagramStructure(sourceXml) !== diagramStructure(dataXml),
	);
	const lineIds = drawn.ids[Symbol.iterator]();
	const itemIds = bound.ids[Symbol.iterator]();
	return {
		dataXml: bound.dataXml,
		ids: shapes.map((shape) => (shape.connector ? lineIds : itemIds).next().value ?? undefined),
	};
}

function presentationsOf(
	shapes: readonly PptxSmartArtDrawingShape[],
	nodes: readonly PptxSmartArtNode[],
	pointOf: (nodeId: string) => string,
): ShapePresentation[] {
	// Layout shapes embed the id of the node whose text they show (`engine-<nodeId>`,
	// `reflow-<...>-<nodeId>`).
	const nodeIds = new Set(nodes.map(({ id }) => id).filter(Boolean));
	const nodeIn = (id: string): string | undefined => {
		if (nodeIds.has(id)) return id;
		for (let at = id.indexOf('-'); at >= 0; at = id.indexOf('-', at + 1))
			if (nodeIds.has(id.slice(at + 1))) return id.slice(at + 1);
		return undefined;
	};
	const named = shapes.map(({ id, presentation }) => {
		if (presentation)
			return id.endsWith(`-${presentation.pointId}`) ? presentation.pointId : undefined;
		return nodeIn(id);
	});
	const owned = new Set(named);
	return shapes.map((shape, index) => {
		// One of an arrangement without node ids belongs to the node at its position.
		const positional = shape.presentation ? undefined : nodes[index]?.id;
		const nodeId = named[index] ?? (positional && !owned.has(positional) ? positional : undefined);
		const textOf = shape.presentation && shape.text ? nodeIn(shape.id) : undefined;
		const [point, kind] = shape.presentation?.pointId.split(/(?=#(?:par|sib)Trans$)/u) ?? [];
		return {
			id: shape.id,
			...(point !== undefined && { pointId: `${pointOf(point)}${kind ?? ''}` }),
			...(shape.presentation && { role: shape.presentation.role }),
			...(nodeId !== undefined && { nodeId: pointOf(nodeId) }),
			...(textOf !== undefined && { textOf: pointOf(textOf) }),
			...(shape.styleLabel && { styleLabel: shape.styleLabel }),
		};
	});
}
