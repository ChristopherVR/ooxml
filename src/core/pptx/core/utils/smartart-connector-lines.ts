/**
 * The connector lines of a SmartArt diagram as cached drawing shapes: unfilled open paths behind
 * the diagram's own shapes, the way PowerPoint keeps them in the drawing part.
 *
 * @module smartart-connector-lines
 */
import type { DiagramData } from '../../../diagram/model';
import { diagramConnectorShapes } from '../../../diagram/connector-shapes';
import type { SmartArtLayoutResult } from '../../../diagram/layout/smartart-layout-types';
import type { DiagramDrawingShape, DiagramPath } from '../../../diagram/types';
import { EMU_PER_PX } from '../constants';
import type {
	CustomGeometryPath,
	CustomGeometrySegment,
	PptxCustomPathProperties,
	PptxElement,
	PptxSmartArtDrawingShape,
} from '../types';
import { customGeometryPathsToSvg } from '../geometry/custom-geometry';
import type { DrawingBounds } from './smartart-decompose-dispatch';
import {
	tagSmartArtElementConnector,
	tagSmartArtElementStyleLabel,
} from './smartart-element-style-label';
import { makeShapeElement } from './smartart-helpers';

/** The straight pieces of a connector's path; the engine routes no curves. */
function segments(path: DiagramPath): CustomGeometrySegment[] {
	return path.commands.flatMap((command): CustomGeometrySegment[] => {
		if (command.op !== 'M' && command.op !== 'L') return [];
		const pt = { x: command.x, y: command.y };
		return [command.op === 'M' ? { type: 'moveTo', pt } : { type: 'lineTo', pt }];
	});
}

/** The custom geometry of a generated connector shape. */
export function connectorGeometry(shape: DiagramDrawingShape): PptxCustomPathProperties {
	const customGeometryPaths = (shape.paths ?? []).map((path): CustomGeometryPath => ({
		width: path.width ?? shape.frame.width,
		height: path.height ?? shape.frame.height,
		fillMode: 'none',
		segments: segments(path),
	}));
	return {
		pathData: customGeometryPathsToSvg(customGeometryPaths),
		pathWidth: shape.frame.width,
		pathHeight: shape.frame.height,
		customGeometryPaths,
	};
}

/** What a drawing shape keeps about the line it draws. */
export function connectorLink(
	shape: DiagramDrawingShape,
): NonNullable<PptxSmartArtDrawingShape['connector']> | undefined {
	const nodeId = shape.connector?.nodeId;
	return nodeId ? { nodeId, role: shape.sourceLayoutRole ?? '' } : undefined;
}

/**
 * The lines the layout engine routed, as shapes on the slide. A diagram with a shape moved by hand
 * gets none: that shape has left the place its line was routed to.
 */
export function connectorLineElements(
	result: SmartArtLayoutResult,
	data: Pick<DiagramData, 'colorTransform'>,
	nodes: readonly DiagramData['nodes'][number][],
	bounds: DrawingBounds,
	fallbackColor: string,
): PptxElement[] {
	const lines = result.connectorLines?.lines ?? [];
	if (lines.length === 0 || nodes.some((node) => node.customLayout)) return [];
	const roles = data.colorTransform?.roleColors;
	return diagramConnectorShapes(lines, { nodes }, undefined, undefined).flatMap((shape) => {
		const link = connectorLink(shape);
		if (!link) return [];
		const label = shape.sourceStyleLabel;
		// The label comes from the layout definition; only an own key names a role.
		const colors = label && roles && Object.hasOwn(roles, label) ? roles[label]?.line : undefined;
		const index = Math.max(
			0,
			nodes.findIndex((node) => node.id === link.nodeId),
		);
		const px = (emu: number): number => emu / EMU_PER_PX;
		const element = makeShapeElement(
			`sa-conn-${link.nodeId}`,
			bounds.x + px(shape.frame.x),
			bounds.y + px(shape.frame.y),
			px(shape.frame.width),
			px(shape.frame.height),
			'custom',
			'none',
			'',
			{
				strokeColor: (colors?.length ? colors[index % colors.length] : undefined) ?? fallbackColor,
				strokeWidth: 1,
				...connectorGeometry(shape),
			},
		);
		tagSmartArtElementConnector(element, link);
		return [tagSmartArtElementStyleLabel(element, label)];
	});
}

/**
 * Whether a drawing shape is a line between two others and not an item: one the layout engine drew,
 * or an unfilled open path without words, as PowerPoint caches its own.
 */
export function isSmartArtConnectorLine(shape: PptxSmartArtDrawingShape): boolean {
	if (shape.connector) return true;
	const paths = shape.customGeometryPaths;
	return (
		Boolean(paths?.length) &&
		shape.fillNone === true &&
		!shape.text?.trim() &&
		paths!.every((path) => path.segments.every(({ type }) => type !== 'close'))
	);
}
