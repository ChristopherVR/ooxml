import { parseSvgMarkup } from '../../pdf/write/pdf-svg-dom';

type Matrix = readonly [number, number, number, number, number, number];

export interface PlacedSvgText {
	text: string;
	/** On the slide, in points: the anchor of the text on its baseline. */
	x: number;
	y: number;
	/** Degrees clockwise. */
	angle: number;
	anchor: string;
}

const POINTS = 72 / 96;

const times = (a: Matrix, b: Matrix): Matrix => [
	a[0] * b[0] + a[2] * b[1],
	a[1] * b[0] + a[3] * b[1],
	a[0] * b[2] + a[2] * b[3],
	a[1] * b[2] + a[3] * b[3],
	a[0] * b[4] + a[2] * b[5] + a[4],
	a[1] * b[4] + a[3] * b[5] + a[5],
];

function parseTransform(value: string | null): Matrix {
	let matrix: Matrix = [1, 0, 0, 1, 0, 0];
	for (const [, name, list] of (value ?? '').matchAll(/(\w+)\(([^)]*)\)/gu)) {
		const [a = 0, b = 0, c = 0] = (list ?? '').split(/[\s,]+/u).map(Number);
		if (name === 'translate') matrix = times(matrix, [1, 0, 0, 1, a, b]);
		else if (name === 'scale') matrix = times(matrix, [a, 0, 0, b, 0, 0]);
		else if (name === 'rotate') {
			const [cos, sin] = [Math.cos((a * Math.PI) / 180), Math.sin((a * Math.PI) / 180)];
			matrix = times(matrix, [cos, sin, -sin, cos, b - b * cos + c * sin, c - b * sin - c * cos]);
		}
	}
	return matrix;
}

/** Where each `<text>` of a slide starts, or each of its `<tspan>`s that has a place of its own. */
export async function placedSvgText(svg: string): Promise<PlacedSvgText[]> {
	const root = await parseSvgMarkup(svg);
	const found: PlacedSvgText[] = [];
	const walk = (element: Element, parent: Matrix) => {
		const matrix = times(parent, parseTransform(element.getAttribute('transform')));
		const children = Array.from(element.childNodes).filter(
			(node): node is Element => node.nodeType === 1,
		);
		if (element.localName !== 'text') {
			for (const child of children) walk(child, matrix);
			return;
		}
		const placed = children.filter((child) => child.hasAttribute('y'));
		for (const piece of placed.length ? placed : [element]) {
			const [x, y] = [Number(piece.getAttribute('x')), Number(piece.getAttribute('y'))];
			const [a, b, c, d, e, f] = matrix;
			found.push({
				text: piece.textContent ?? '',
				x: (a * x + c * y + e) * POINTS,
				y: (b * x + d * y + f) * POINTS,
				angle: Math.round((Math.atan2(b, a) * 180) / Math.PI),
				anchor: element.getAttribute('text-anchor') ?? 'start',
			});
		}
	};
	if (root) walk(root, [1, 0, 0, 1, 0, 0]);
	return found;
}
