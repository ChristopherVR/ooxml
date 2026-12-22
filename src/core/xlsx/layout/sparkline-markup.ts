// The sparkline descriptor (a unit box) as SVG shapes in a cell of `w` x `h` pixels: the grid
// paints them behind the cell's text, and the PDF writer prints the same shapes.
import type { SparklineView } from './sparkline-view';

const fixed = (n: number): string => String(Math.round(n * 100) / 100);

function shape(tag: string, attributes: Record<string, string | number>): string {
	const list = Object.entries(attributes).map(
		([name, value]) => ` ${name}="${typeof value === 'number' ? fixed(value) : value}"`,
	);
	return `<${tag}${list.join('')}/>`;
}

/** The axis, columns, lines and markers of `view`, in paint order. `scale` is 1 at 100 percent. */
export function sparklineShapes(view: SparklineView, w: number, h: number, scale = 1): string {
	const stroke = Math.max(0.5, view.lineWeightPt * (96 / 72) * scale);
	const radius = view.markers.length ? Math.max(1.5 * scale, stroke * 1.25) : 0;
	const pad = 2 * scale + (view.type === 'line' ? Math.max(radius, stroke / 2) : 0);
	const innerW = Math.max(0, w - 2 * pad);
	const innerH = Math.max(0, h - 2 * pad);
	const px = (x: number) => pad + x * innerW;
	const py = (y: number) => pad + y * innerH;
	const shapes: string[] = [];
	if (view.axis)
		shapes.push(
			shape('line', {
				x1: pad,
				x2: pad + innerW,
				y1: py(view.axis.y),
				y2: py(view.axis.y),
				stroke: view.axis.color,
				'stroke-width': Math.max(1, scale),
				'shape-rendering': 'crispEdges',
			}),
		);
	for (const column of view.columns) {
		// A column at the edge of its scale keeps a one-pixel sliver, as Excel draws it.
		const height = column.h * innerH;
		shapes.push(
			shape('rect', {
				x: px(column.x),
				y: height < 1 && column.y >= 0.5 ? py(column.y) - 1 : py(column.y),
				width: Math.max(1, column.w * innerW),
				height: Math.max(1, height),
				fill: column.color,
			}),
		);
	}
	for (const line of view.lines) {
		if (line.length === 1) continue;
		shapes.push(
			shape('polyline', {
				points: line.map((p) => `${fixed(px(p.x))},${fixed(py(p.y))}`).join(' '),
				fill: 'none',
				stroke: view.color,
				'stroke-width': stroke,
				'stroke-linejoin': 'round',
				'stroke-linecap': 'round',
			}),
		);
	}
	for (const marker of view.markers)
		shapes.push(
			shape('circle', { cx: px(marker.x), cy: py(marker.y), r: radius, fill: marker.color }),
		);
	return shapes.join('');
}
