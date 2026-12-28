import { CurveArrangement, CurveLimitError, type CurveShape } from '../geometry/curve-arrangement';
import { boxOfLoop } from '../geometry/curve-loops';
import { CurveOffsetError, offsetOutline } from '../geometry/curve-offset';
import { distanceBetween, partOf, pointOn, type CurvePiece } from '../geometry/curve-piece';
import type { VisioOperation } from './edit-operation-commands';
import type { OperationOutline } from './operation-geometry';
import { fail } from './package-common';

/** One new shape: its outlines, and which of the shapes that went in it looks like. */
export interface OperationResult {
	outlines: OperationOutline[];
	operand: number;
}

const MAX_PIECES = 4000;
/** Steps of the geometry; a drawing of the largest allowed size with ordinary outlines takes 1%. */
const MAX_WORK = 30_000_000;
const NEAR = 1e-5;
/** Visio makes no shape narrower than this part of the smaller side of the smallest shape. */
const THIN = 1e-4;

const backwards = (pieces: readonly CurvePiece[]) =>
	[...pieces].reverse().map((piece) => partOf(piece, 1, 0));
const startOf = (pieces: readonly CurvePiece[]) => pointOn(pieces[0]!, 0);
const endOf = (pieces: readonly CurvePiece[]) => pointOn(pieces.at(-1)!, 1);
const isClosed = (pieces: readonly CurvePiece[]) =>
	distanceBetween(startOf(pieces), endOf(pieces)) < NEAR;

/**
 * The widest piece that Visio leaves out, in inches (`operations-native.md`), for the selected shapes,
 * each with the outlines of all of its members.
 */
export function thinnestPiece(shapes: readonly CurveShape[]): number {
	const sides = shapes.flatMap((shape) => {
		const pieces = shape.flatMap((contour) => contour.pieces);
		if (!pieces.length) return [];
		const box = boxOfLoop(pieces);
		// A straight line has only one side.
		return [box.maxX - box.minX, box.maxY - box.minY].filter((side) => side > NEAR);
	});
	return sides.reduce((least, side) => Math.min(least, side), Infinity) * THIN + 1e-9;
}
/** How far a closed outline reaches across its longest segment. */
function widthOf(pieces: readonly CurvePiece[]): number {
	let length = 0;
	let along = { x: 1, y: 0 };
	for (const piece of pieces) {
		const from = pointOn(piece, 0);
		const to = pointOn(piece, 1);
		const size = distanceBetween(from, to);
		if (size > length)
			[length, along] = [size, { x: (to.x - from.x) / size, y: (to.y - from.y) / size }];
	}
	let low = Infinity;
	let high = -Infinity;
	for (const piece of pieces)
		for (const at of [0, 0.25, 0.5, 0.75]) {
			const point = pointOn(piece, at);
			const across = point.y * along.x - point.x * along.y;
			low = Math.min(low, across);
			high = Math.max(high, across);
		}
	return high - low;
}

/**
 * Join: the outlines from the last to the first, each run backwards as Visio does it, with those that
 * share an end made into one.
 */
function joined(shapes: readonly CurveShape[], spend: () => void): OperationOutline[] {
	const rest = shapes
		.flat()
		.map(({ pieces }) => backwards(pieces))
		.reverse();
	const result: OperationOutline[] = [];
	while (rest.length) {
		let run = rest.shift()!;
		for (let found = true; found && !isClosed(run);) {
			found = false;
			for (let i = 0; i < rest.length && !found; i++) {
				spend();
				const other = rest[i]!;
				if (isClosed(other)) continue;
				const meets = (a: { x: number; y: number }, b: { x: number; y: number }) =>
					distanceBetween(a, b) < NEAR;
				if (meets(endOf(run), startOf(other))) run = [...run, ...other];
				else if (meets(endOf(run), endOf(other))) run = [...run, ...backwards(other)];
				else if (meets(startOf(run), endOf(other))) run = [...other, ...run];
				else if (meets(startOf(run), startOf(other))) run = [...backwards(other), ...run];
				else continue;
				rest.splice(i, 1);
				found = true;
			}
		}
		result.push({ pieces: run, fill: isClosed(run) });
	}
	return result;
}

/** The outlines at the distance on both sides of each outline, each a shape of its own. */
function offsets(
	shapes: readonly CurveShape[],
	distance: number,
	spend: () => void,
): OperationResult[] {
	const crossings = (pieces: readonly CurvePiece[]) =>
		new CurveArrangement([[{ pieces, fill: false }]], spend, MAX_PIECES).strands().length;
	return shapes.flatMap((shape, operand) =>
		shape.flatMap(({ pieces }) =>
			[distance, -distance].map((side) => {
				const moved = offsetOutline(pieces, side);
				// Where the outline runs into itself, Visio leaves loose bits that nobody asked for.
				if (crossings(moved) > crossings(pieces)) throw new CurveOffsetError('distance');
				return { outlines: [{ pieces: moved, fill: isClosed(moved) }], operand };
			}),
		),
	);
}

/** Work out what an operation makes of the outlines of the selected shapes, in page inches. */
export function operationOutlines(
	operation: VisioOperation,
	shapes: readonly CurveShape[],
	distance: number,
	check: () => void,
	/** Fragment and Trim make no shape as narrow as this. */
	thin = 0,
): OperationResult[] {
	let work = 0;
	const spend = () => {
		if ((work += 1) > MAX_WORK) throw new CurveLimitError('Too much work.');
		if (!(work & 1023)) check();
	};
	const single = (outlines: OperationOutline[]): OperationResult[] =>
		outlines.length ? [{ outlines, operand: 0 }] : [];
	const count = shapes.flat().reduce((sum, { pieces }) => sum + pieces.length, 0);
	try {
		if (count > MAX_PIECES) throw new CurveLimitError('Too many outline segments.');
		if (operation === 'combine')
			return single(shapes.flat().map(({ pieces, fill }) => ({ pieces, fill })));
		if (operation === 'join') return single(joined(shapes, spend));
		if (operation === 'offset') return offsets(shapes, distance, spend);
		// Only what bounds an area counts for these three; the others work with every line.
		const areas = ['union', 'intersect', 'subtract'].includes(operation);
		const cut = new CurveArrangement(
			areas ? shapes.map((shape) => shape.filter(({ fill }) => fill)) : shapes,
			spend,
			MAX_PIECES,
		);
		const filled = (loops: readonly (readonly CurvePiece[])[]) =>
			loops.map((pieces) => ({ pieces, fill: true }));
		if (operation === 'trim')
			// The last shape first, as in Visio: closed outlines that stay whole cover each other so.
			return cut
				.strands()
				.reverse()
				.filter(({ pieces, closed }) => {
					if (closed) return true;
					const box = boxOfLoop(pieces);
					return Math.hypot(box.maxX - box.minX, box.maxY - box.minY) > thin;
				})
				.map(({ pieces, closed }) => ({ outlines: [{ pieces, fill: closed }], operand: 0 }));
		if (operation === 'fragment')
			return cut
				.faces()
				.filter(([outer]) => widthOf(outer!) > thin)
				.map((loops) => ({ outlines: filled(loops), operand: 0 }));
		return single(
			filled(
				cut.area((inside) =>
					operation === 'union'
						? inside.includes(true)
						: operation === 'intersect'
							? !inside.includes(false)
							: inside[0]! && !inside.includes(true, 1),
				),
			),
		);
	} catch (error) {
		if (error instanceof CurveOffsetError)
			fail(
				'UNSUPPORTED_OPERATION',
				error.reason === 'curve'
					? 'Offset cannot follow a curve that meets another line at a corner, or that comes to a point.'
					: 'The distance is too large for one of the outlines. Choose a smaller one.',
			);
		if (error instanceof CurveLimitError)
			fail(
				'LIMIT_OPERATION',
				'The outlines of these shapes are too complex, or lie too close to each other, for this operation.',
			);
		throw error;
	}
}
