import { withConnectorPresentations } from '../../../../diagram/write/connector-presentation';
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
 */
export function bindSmartArtDrawingShapes(
	dataXml: string,
	shapes: readonly PptxSmartArtDrawingShape[],
	nodes: readonly PptxSmartArtNode[],
	createModelId: () => string,
	pointOf: (nodeId: string) => string = (nodeId) => nodeId,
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
	// Layout shapes that name no layout node embed the id of their node (`engine-<nodeId>`,
	// `reflow-<...>-<nodeId>`).
	const named = shapes.map(({ id, presentation }) => {
		if (presentation)
			return id.endsWith(`-${presentation.pointId}`) ? presentation.pointId : undefined;
		return nodes.find((node) => node.id && (id === node.id || id.endsWith(`-${node.id}`)))?.id;
	});
	const owned = new Set(named);
	return shapes.map((shape, index) => {
		// One of an arrangement without node ids belongs to the node at its position.
		const positional = shape.presentation ? undefined : nodes[index]?.id;
		const nodeId = named[index] ?? (positional && !owned.has(positional) ? positional : undefined);
		const [point, kind] = shape.presentation?.pointId.split(/(?=#(?:par|sib)Trans$)/u) ?? [];
		return {
			id: shape.id,
			...(point !== undefined && { pointId: `${pointOf(point)}${kind ?? ''}` }),
			...(shape.presentation && { role: shape.presentation.role }),
			...(nodeId !== undefined && { nodeId: pointOf(nodeId) }),
			...(shape.styleLabel && { styleLabel: shape.styleLabel }),
		};
	});
}
