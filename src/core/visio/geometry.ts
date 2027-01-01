import { splineGeometry } from './spline-geometry';
import type { PolylineBudget } from './polyline-budget';
import { geometryRow } from './complex-geometry';
import type { CurveWork } from './nurbs-flatten';
import { clipInfiniteLine, type InfiniteLineFrame } from './infinite-line';
import { roundCorners } from './rounded-corners';
import type { VisioGeometry, VisioGeometryEnd, VisioMatrix } from './model';
import { number, type Cells, type Report, type Sheet } from './sheet';

const clean = (value: number) => (Math.abs(value) < 1e-12 ? 0 : Number(value.toFixed(9)));
const point = (x: number, y: number) => `${clean(x)} ${clean(y)}`;
/** Visio Pin/LocPin, angle and flips, mapping shape coordinates to its parent's coordinates. */
export function shapeTransform(
	cells: Cells,
	width: number,
	height: number,
	report?: Report,
): VisioMatrix {
	return shapeTransformDetails(cells, width, height, report).transform;
}
/** One cached transform read also retains the actual parent-space rotation pin. */
export function shapeTransformDetails(
	cells: Cells,
	width: number,
	height: number,
	report?: Report,
) {
	const pinX = number(cells, 'PinX', width / 2, report),
		pinY = number(cells, 'PinY', height / 2, report);
	const angle = number(cells, 'Angle', 0, report);
	const flipX = number(cells, 'FlipX', 0, report) !== 0,
		flipY = number(cells, 'FlipY', 0, report) !== 0;
	return {
		rotation: { pinX, pinY, angle },
		...(flipX && { flipX }),
		...(flipY && { flipY }),
		transform: transform(
			pinX,
			pinY,
			number(cells, 'LocPinX', width / 2, report),
			number(cells, 'LocPinY', height / 2, report),
			angle,
			flipX,
			flipY,
		),
	};
}

/**
 * A full ellipse from its centre and the offsets of its two control points. The points are the ends of
 * two conjugate radii, not always of the axes: a skewed or projected circle has them at any angle.
 */
function ellipsePath(x: number, y: number, a: number, b: number, c: number, d: number): string {
	let rx = Math.hypot(a, b),
		ry = Math.hypot(c, d),
		angle = Math.atan2(b, a);
	if (Math.abs(a * c + b * d) > 1e-7 * Math.max(1, rx * ry)) {
		// The axes are where the distance from the centre, |(a, b) cos t + (c, d) sin t|, is extreme.
		const t = Math.atan2(2 * (a * c + b * d), a * a + b * b - c * c - d * d) / 2;
		const major = [a * Math.cos(t) + c * Math.sin(t), b * Math.cos(t) + d * Math.sin(t)] as const;
		const area = Math.abs(a * d - b * c);
		[a, b] = major;
		rx = Math.hypot(a, b);
		ry = area / rx;
		angle = Math.atan2(b, a);
	}
	const rotation = clean((angle * 180) / Math.PI);
	return `M ${point(x + a, y + b)} A ${point(rx, ry)} ${rotation} 0 1 ${point(x - a, y - b)} A ${point(rx, ry)} ${rotation} 0 1 ${point(x + a, y + b)} Z`;
}

export function transform(
	x: number,
	y: number,
	localX: number,
	localY: number,
	angle: number,
	flipX = false,
	flipY = false,
): VisioMatrix {
	const cos = Math.cos(angle),
		sin = Math.sin(angle);
	const a = cos * (flipX ? -1 : 1),
		b = sin * (flipX ? -1 : 1);
	const c = -sin * (flipY ? -1 : 1),
		d = cos * (flipY ? -1 : 1);
	return [a, b, c, d, x - a * localX - c * localY, y - b * localX - d * localY];
}
function ellipticalArc(
	startX: number,
	startY: number,
	x: number,
	y: number,
	midX: number,
	midY: number,
	angle: number,
	signedRatio: number,
): string | undefined {
	// Visio 16 ignores the sign, which a shape with a negative height can bring in.
	const ratio = Math.abs(signedRatio);
	const cos = Math.cos(angle),
		sin = Math.sin(angle);
	const normalize = (px: number, py: number) =>
		[px * cos + py * sin, (-px * sin + py * cos) * ratio] as const;
	const [ax, ay] = normalize(startX, startY),
		[bx, by] = normalize(midX, midY),
		[cx, cy] = normalize(x, y);
	const denominator = 2 * (ax * (by - cy) + bx * (cy - ay) + cx * (ay - by));
	// Without a curve Visio 16 draws a straight line. It goes over the control point when that lies
	// outside the circle around start and end.
	if (Math.abs(denominator) < 1e-12) {
		const outside = (midX - startX) * (midX - x) + (midY - startY) * (midY - y) > 1e-12;
		return `${outside ? `L ${point(midX, midY)} ` : ''}L ${point(x, y)}`;
	}
	const aa = ax * ax + ay * ay,
		bb = bx * bx + by * by,
		cc = cx * cx + cy * cy;
	const ux = (aa * (by - cy) + bb * (cy - ay) + cc * (ay - by)) / denominator;
	const uy = (aa * (cx - bx) + bb * (ax - cx) + cc * (bx - ax)) / denominator;
	const radius = Math.hypot(ax - ux, ay - uy);
	const tau = Math.PI * 2;
	const start = Math.atan2(ay - uy, ax - ux),
		mid = Math.atan2(by - uy, bx - ux),
		end = Math.atan2(cy - uy, cx - ux);
	const span = (end - start + tau) % tau,
		middle = (mid - start + tau) % tau;
	const sweep = middle <= span ? 1 : 0;
	const large = (sweep ? span : tau - span) > Math.PI ? 1 : 0;
	if (!Number.isFinite(radius) || radius > 1e9) return undefined;
	return `A ${point(radius, radius / ratio)} ${clean((angle * 180) / Math.PI)} ${large} ${sweep} ${point(x, y)}`;
}
/** Rows drawn as one line or curve command (splines, NURBS and polylines are tracked apart). */
const SEGMENT_ROWS = new Set([
	'LineTo',
	'RelLineTo',
	'ArcTo',
	'EllipticalArcTo',
	'RelEllipticalArcTo',
	'RelQuadBezTo',
	'RelCubBezTo',
]);
/** Converts the supported cached Geometry rows into inert SVG path data. */
export function geometryPaths(
	sheet: Sheet,
	width: number,
	height: number,
	report: Report,
	consume: () => void,
	consumeWork: CurveWork = () => {},
	frame?: InfiniteLineFrame,
	polylines?: PolylineBudget,
): VisioGeometry[] {
	const geometry: VisioGeometry[] = [];
	const rounding = number(sheet.cells, 'Rounding', 0, report);
	if (rounding < 0)
		report('invalid-corner-rounding', 'Negative saved corner rounding was ignored.');
	for (const section of sheet.sections.values()) {
		if (
			section.name !== 'Geometry' ||
			section.deleted ||
			number(section.cells, 'NoShow', 0, report)
		)
			continue;
		const commands: string[] = [];
		/** The last infinite line, and how what follows it is filled. */
		let infinite: { alone: string; stroke: string; fill: string } | undefined;
		const rows = [...section.rows.values()]
			.filter((row) => !row.deleted)
			.sort((a, b) => Number(a.index) - Number(b.index));
		/** Whether each coordinate was read, and none is a default. */
		let certain = rounding > 0;
		/** The commands that are the points of a curve. */
		const curves = new Set<number>();
		let currentX = 0,
			currentY = 0,
			currentValid = false,
			supported = true;
		// The first and last drawing rows decide how arrowheads set the line back.
		let firstEnd: VisioGeometryEnd | undefined,
			lastEnd: VisioGeometryEnd | undefined,
			firstExplicit = false,
			lastExplicit = false;
		const drawn = (kind: VisioGeometryEnd, explicit: boolean) => {
			if (!firstEnd) {
				firstEnd = kind;
				firstExplicit = explicit;
			}
			lastEnd = kind;
			lastExplicit = explicit;
		};
		for (let rowIndex = 0; rowIndex < rows.length; rowIndex++) {
			const row = rows[rowIndex]!;
			consume();
			if (row.type === 'SplineStart') {
				let end = rowIndex + 1;
				while (end < rows.length && rows[end]!.type === 'SplineKnot') {
					consume();
					end++;
				}
				if (end - rowIndex - 1 > 254) {
					report(
						'geometry-limit',
						'A spline exceeds 256 control points; its geometry section was omitted.',
					);
					supported = false;
				} else if (!currentValid || rowIndex === 0 || rows[rowIndex - 1]!.type === 'Ellipse') {
					report(
						'invalid-spline',
						'A spline requires a preceding endpoint row; its geometry section was omitted.',
					);
					supported = false;
				} else {
					const spline = splineGeometry(
						row,
						rows.slice(rowIndex + 1, end),
						currentX,
						currentY,
						report,
						consume,
						consumeWork,
					);
					if (spline) {
						curves.add(commands.length);
						commands.push(spline.path);
						drawn('curve', true);
						currentX = spline.endX;
						currentY = spline.endY;
						currentValid = true;
					} else {
						supported = false;
						currentValid = false;
					}
				}
				rowIndex = end - 1;
				continue;
			}
			const relative = row.type.startsWith('Rel');
			const xScale = relative ? width : 1,
				yScale = relative ? height : 1;
			const cell = (name: string, fallback = 0) =>
				number(row.cells, name, fallback, (code, message, context) => {
					// A defaulted coordinate must not turn an invalid path into a rounded one.
					certain = false;
					report(code, message, context);
				});
			if (!row.cells.has('X') || !row.cells.has('Y')) certain = false;
			const x = cell('X') * xScale,
				y = cell('Y') * yScale;
			let nextX = x,
				nextY = y;
			let emitted = commands.length;
			// Its bow belongs to another chord than the one from the far end of an infinite line.
			const bent = !(rows[rowIndex - 1]?.type === 'InfiniteLine' && row.type.includes('ArcTo'));
			switch (bent ? row.type : 'LineTo') {
				case 'MoveTo':
				case 'RelMoveTo':
					commands.push(`M ${point(x, y)}`);
					break;
				case 'LineTo':
				case 'RelLineTo':
					commands.push(`L ${point(x, y)}`);
					break;
				case 'RelQuadBezTo':
					commands.push(`Q ${point(cell('A') * width, cell('B') * height)} ${point(x, y)}`);
					break;
				case 'RelCubBezTo':
					commands.push(
						`C ${point(cell('A') * width, cell('B') * height)} ${point(cell('C') * width, cell('D') * height)} ${point(x, y)}`,
					);
					break;
				case 'ArcTo': {
					const bow = cell('A'),
						chord = Math.hypot(x - currentX, y - currentY);
					if (Math.abs(bow) < 1e-12 || chord < 1e-12) commands.push(`L ${point(x, y)}`);
					else {
						const radius = (chord * chord) / (8 * Math.abs(bow)) + Math.abs(bow) / 2;
						commands.push(
							`A ${point(radius, radius)} 0 ${Math.abs(bow) > chord / 2 ? 1 : 0} ${bow < 0 ? 0 : 1} ${point(x, y)}`,
						);
					}
					break;
				}
				case 'EllipticalArcTo':
				case 'RelEllipticalArcTo': {
					const command = ellipticalArc(
						currentX,
						currentY,
						x,
						y,
						cell('A') * xScale,
						cell('B') * yScale,
						cell('C'),
						cell('D', 1),
					);
					if (command) commands.push(command);
					else {
						supported = false;
						report(
							'invalid-geometry',
							'Invalid elliptical arc parameters; its geometry section was omitted.',
						);
					}
					break;
				}
				case 'InfiniteLine': {
					// A and B are absolute shape-local points on the line. It is drawn only where it
					// crosses the page; equal points draw nothing.
					const ax = cell('A'),
						ay = cell('B');
					if (![x, y, ax, ay].every(Number.isFinite)) {
						supported = false;
						report(
							'invalid-geometry',
							'Invalid infinite line points; its geometry section was omitted.',
						);
						break;
					}
					if (!frame) {
						supported = false;
						report(
							'unsupported-geometry',
							'InfiniteLine needs its page frame; its geometry section was omitted.',
						);
						break;
					}
					const segment = clipInfiniteLine(x, y, ax, ay, frame);
					// Visio 16 forgets the rows before an infinite line. Those after it go on from the end
					// that lies away from its second point, and their fill starts at its first point.
					commands.length = 0;
					curves.clear();
					firstEnd = lastEnd = infinite = undefined;
					firstExplicit = lastExplicit = false;
					if (segment) {
						const [backX, backY, frontX, frontY] = segment;
						infinite = {
							alone: `M ${point(backX, backY)} L ${point(frontX, frontY)}`,
							stroke: `M ${point(frontX, frontY)} L ${point(backX, backY)}`,
							fill: `M ${point(x, y)} L ${point(backX, backY)}`,
						};
						commands.push(`M ${point(backX, backY)}`);
					} else commands.push(`M ${point(x, y)}`);
					// The bow of an arc after it is still measured from the row before.
					[nextX, nextY] = [currentX, currentY];
					break;
				}
				case 'Ellipse': {
					const a = cell('A') - x,
						b = cell('B') - y;
					const c = cell('C') - x,
						d = cell('D') - y;
					commands.push(ellipsePath(x, y, a, b, c, d));
					break;
				}
				case 'PolylineTo':
				case 'PolyLineTo':
				case 'NURBSTo': {
					if (row.type === 'NURBSTo' && (!currentValid || rows[rowIndex - 1]?.type === 'Ellipse')) {
						report(
							'invalid-geometry',
							'NURBSTo requires a usable cached preceding endpoint; its geometry section was omitted.',
						);
						supported = false;
						break;
					}
					const suffix = geometryRow(
						row,
						currentX,
						currentY,
						width,
						height,
						report,
						consume,
						consumeWork,
						polylines,
						!['MoveTo', 'RelMoveTo', undefined].includes(rows[rowIndex - 1]?.type),
					);
					if (suffix) {
						if (row.type === 'NURBSTo') {
							const own = suffix.match(/^M (\S+) (\S+)|(\S+) (\S+)$/)!;
							// A closed curve ends where it starts, and not at the point of the row.
							[nextX, nextY] = [Number(own[1] ?? own[3]), Number(own[2] ?? own[4])];
							if (own[1]) emitted = commands.length -= 1;
						}
						if (row.type === 'NURBSTo') curves.add(commands.length);
						commands.push(suffix);
						drawn(row.type === 'NURBSTo' ? 'curve' : 'polyline', true);
					} else supported = false;
					break;
				}
				default:
					supported = false;
					report(
						'unsupported-geometry',
						`Geometry row ${row.type || '(missing type)'} is unsupported; its geometry section was omitted.`,
					);
			}
			// For a single-command row the command letter tells a line from a curve.
			const own = commands[emitted];
			if (own && commands.length === emitted + 1 && SEGMENT_ROWS.has(row.type))
				drawn(own.startsWith('L') ? 'line' : 'curve', false);
			currentValid =
				Number.isFinite(number(row.cells, 'X', NaN)) &&
				Number.isFinite(number(row.cells, 'Y', NaN)) &&
				Number.isFinite(x) &&
				Number.isFinite(y);
			currentX = nextX;
			currentY = nextY;
		}
		// Nothing goes on from an infinite line.
		if (commands.length === 1 && rows.at(-1)!.type === 'InfiniteLine') commands.length = 0;
		if (!supported) continue;
		const rounded =
			certain && commands.length ? roundCorners(commands, rounding, point, curves) : undefined;
		// Charge the extra commands beyond the already charged source rows.
		if (rounded) for (let i = 0; i < rounded.added; i++) consume();
		else if (rounding > 0 && commands.length)
			report(
				'unsupported-corner-rounding',
				'Corner rounding needs valid saved coordinates; this geometry was left unchanged.',
			);
		const stroke = !number(section.cells, 'NoLine', 0, report),
			fill = !number(section.cells, 'NoFill', 0, report);
		const path = rounded?.path ?? commands.join(' ');
		const ends =
			firstEnd && lastEnd && (firstExplicit || lastExplicit)
				? { ends: [firstEnd, lastEnd] as const }
				: {};
		if (infinite) {
			// Without rows after it, an infinite line is an open stroke that never fills.
			const rest = path.replace(/^M \S+ \S+/, '');
			if (rest && fill) geometry.push({ path: infinite.fill + rest, fill, stroke: false });
			geometry.push({ path: rest ? infinite.stroke + rest : infinite.alone, fill: false, stroke });
		}
		// SVG implicitly closes filled paths; leave strokes open unless the source returns to its origin.
		else if (commands.length) geometry.push({ path, fill, stroke, ...ends });
	}
	return geometry;
}
