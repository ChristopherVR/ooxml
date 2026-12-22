// The bent hierarchy lines of an interpreted preview as drawing shapes: an unfilled polyline each,
// coloured by its own style label (`parChTrans1D2` and the like), as cached drawings hold them.
import { applyDiagramRoleColors } from './layout-role-style';
import type { ConnectorLine } from './engine/connector-lines';
import type { DiagramColorStyleLabel, DiagramDrawingShape, DiagramStyleLabel } from './types';

const EMU_PER_POINT = 12700;

export function diagramConnectorShapes(
	lines: readonly ConnectorLine[],
	input: { nodes: readonly { id: string }[] },
	colors: readonly DiagramColorStyleLabel[] | undefined,
	styles: readonly DiagramStyleLabel[] | undefined,
): DiagramDrawingShape[] {
	return lines.map((line, index) => {
		const points = line.points.map(({ x, y }) => ({
			x: Math.round(x * EMU_PER_POINT),
			y: Math.round(y * EMU_PER_POINT),
		}));
		const xs = points.map(({ x }) => x);
		const ys = points.map(({ y }) => y);
		const x = Math.min(...xs);
		const y = Math.min(...ys);
		const width = Math.max(...xs) - x;
		const height = Math.max(...ys) - y;
		const style = styles?.find(({ name }) => name === line.styleLabel);
		const shape: DiagramDrawingShape = {
			modelId: `preview-connector-${index}`,
			frame: { x, y, width, height },
			geometry: 'custom',
			paths: [
				{
					width,
					height,
					fill: 'none',
					commands: points.map((point, at) => ({
						op: at === 0 ? ('M' as const) : ('L' as const),
						x: point.x - x,
						y: point.y - y,
					})),
				},
			],
			fill: { kind: 'none' },
			line: {
				widthEmu: EMU_PER_POINT,
				fill: { kind: 'solid', color: { kind: 'scheme', value: 'accent1', transforms: [] } },
			},
			...(style ? { style } : {}),
			has3d: false,
		};
		applyDiagramRoleColors(
			shape,
			colors?.find(({ name }) => name === line.styleLabel),
			Math.max(
				0,
				input.nodes.findIndex(({ id }) => id === line.nodeId),
			),
		);
		return shape;
	});
}
