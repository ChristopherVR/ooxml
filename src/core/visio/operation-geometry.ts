import {
	boxOf,
	distanceBetween,
	pointOn,
	type CurveBox,
	type CurvePiece,
} from '../geometry/curve-piece';
import { ellipseGeometrySection } from './edit-ellipse-geometry';
import { cells, setCell } from './edit-geometry-cells';

/** One outline of a new shape, in page inches. */
export interface OperationOutline {
	pieces: readonly CurvePiece[];
	/** Bounds an area; an outline that does not is written unfilled. */
	fill: boolean;
}

export function outlineBox(outlines: readonly OperationOutline[]): CurveBox {
	const boxes = outlines.flatMap(({ pieces }) => pieces.map(boxOf));
	return boxes.reduce((all, box) => ({
		minX: Math.min(all.minX, box.minX),
		minY: Math.min(all.minY, box.minY),
		maxX: Math.max(all.maxX, box.maxX),
		maxY: Math.max(all.maxY, box.maxY),
	}));
}

/** The direction of one axis of the ellipse of an arc, and its length as a share of the other's. */
export function ellipseAxes({ u, v }: Extract<CurvePiece, { kind: 'arc' }>): {
	angle: number;
	ratio: number;
} {
	const turn =
		Math.atan2(2 * (u.x * v.x + u.y * v.y), u.x ** 2 + u.y ** 2 - v.x ** 2 - v.y ** 2) / 2;
	const cos = Math.cos(turn),
		sin = Math.sin(turn);
	const p = { x: u.x * cos + v.x * sin, y: u.y * cos + v.y * sin },
		q = { x: v.x * cos - u.x * sin, y: v.y * cos - u.y * sin };
	const ratio = Math.hypot(p.x, p.y) / Math.hypot(q.x, q.y);
	if (Math.abs(ratio - 1) < 1e-7) return { angle: 0, ratio: 1 };
	const angle = Math.atan2(p.y, p.x);
	if (Math.abs(Math.sin(angle)) < 1e-7) return { angle: 0, ratio };
	if (Math.abs(Math.cos(angle)) < 1e-7) return { angle: 0, ratio: 1 / ratio };
	// Half a turn is the same ellipse; Visio names the one from -180 to 0 degrees.
	return { angle: angle > 0 ? angle - Math.PI : angle, ratio };
}

/** Whether the pieces are one whole ellipse with its axes along the page. */
function wholeEllipse(pieces: readonly CurvePiece[]): boolean {
	const [first] = pieces;
	if (first?.kind !== 'arc' || ellipseAxes(first).angle !== 0) return false;
	let sweep = 0;
	for (const piece of pieces) {
		if (piece.kind !== 'arc' || distanceBetween(piece.center, first.center) > 1e-6) return false;
		if (
			distanceBetween(
				pointOn({ ...piece, from: 0, to: 1 }, 0),
				pointOn({ ...first, from: 0, to: 1 }, 0),
			) > 1e-6
		)
			return false;
		sweep += piece.to - piece.from;
	}
	return Math.abs(Math.abs(sweep) - 2 * Math.PI) < 1e-6;
}

const plain = (value: number) =>
	/e/i.test(String(value)) ? value.toFixed(20).replace(/\.?0+$/, '') : String(value);

/**
 * One Geometry section for each outline, in shares of the width and the height of `box`, so that the
 * new shape can be moved, turned and resized without another formula. A turned ellipse needs the two
 * functions Visio writes for one: they work its angle and ratio out again for another size.
 */
export function operationSections(
	shape: Element,
	outlines: readonly OperationOutline[],
	box: CurveBox,
): Element[] {
	const width = box.maxX - box.minX,
		height = box.maxY - box.minY;
	if (outlines.length === 1 && outlines[0]!.fill && wholeEllipse(outlines[0]!.pieces))
		return [ellipseGeometrySection(shape, width, height)];
	const doc = shape.ownerDocument!;
	const node = (name: string) => doc.createElementNS(shape.namespaceURI, name);
	const x = (value: number) => (width ? (value - box.minX) / width : 0),
		y = (value: number) => (height ? (value - box.minY) / height : 0);
	return outlines.map(({ pieces, fill }, index) => {
		const section = node('Section');
		section.setAttribute('N', 'Geometry');
		section.setAttribute('IX', String(index));
		for (const name of ['NoFill', 'NoLine', 'NoShow', 'NoSnap', 'NoQuickDrag'])
			setCell(section, name, name === 'NoFill' && !fill ? 1 : 0);
		let count = 0;
		const row = (
			type: string,
			values: readonly (readonly [string, number, (string | undefined)?])[],
		) => {
			const element = node('Row');
			element.setAttribute('T', type);
			element.setAttribute('IX', String(++count));
			for (const [name, value, formula] of values) setCell(element, name, value, formula);
			if (type === 'RelEllipticalArcTo') cells(element).get('C')?.setAttribute('U', 'DA');
			section.appendChild(element);
		};
		const start = pointOn(pieces[0]!, 0);
		row('RelMoveTo', [
			['X', x(start.x)],
			['Y', y(start.y)],
		]);
		for (const [at, piece] of pieces.entries()) {
			// A closed outline ends exactly where it starts, whatever its arcs round to.
			const last = at === pieces.length - 1;
			const own = pointOn(piece, 1);
			const point = last && distanceBetween(own, start) < 1e-5 ? start : own;
			const end = [
				['X', x(point.x)],
				['Y', y(point.y)],
			] as const;
			if (piece.kind === 'line') row('RelLineTo', end);
			else if (piece.kind === 'cubic') {
				const [, b, c] = piece.points;
				row('RelCubBezTo', [...end, ['A', x(b.x)], ['B', y(b.y)], ['C', x(c.x)], ['D', y(c.y)]]);
			} else {
				const middle = pointOn(piece, 0.5);
				const { angle, ratio } = ellipseAxes(piece);
				const frame = `${[angle, ratio, width, height].map(plain).join(',')},Width,Height`;
				row('RelEllipticalArcTo', [
					...end,
					['A', x(middle.x)],
					['B', y(middle.y)],
					['C', angle, angle ? `_ELLIPSE_THETA(${frame})` : undefined],
					[
						'D',
						ratio,
						angle
							? `_ELLIPSE_ECC(${frame},Geometry${index + 1}.C${count + 1})`
							: width && height
								? `Width/Height*${plain((ratio * height) / width)}`
								: undefined,
					],
				]);
			}
		}
		return section;
	});
}
