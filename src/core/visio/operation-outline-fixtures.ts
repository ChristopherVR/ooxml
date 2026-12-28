import {
	boxOf,
	curveContours,
	distanceBetween,
	pointOn,
	type CurvePiece,
} from '../geometry/curve-piece';
import { outlineReaders } from './edit-connector-outline-read';
import { shapesOf } from './edit-master-add';
import { openEditablePackage } from './edit-package';
import { masterTemplate } from './edit-text-scope';
import { DEFAULTS } from './package-common';
import { related, visioXml } from './parts';
import { attribute, children } from './sheet';

/** Outlines of a page: for each shape its paths, each as what does not depend on where it starts. */
export type OutlineKeys = Record<string, string[]>;

const round = (value: number) => (Math.round(value * 1000) / 1000 + 0).toFixed(3);

/** One path as its segments in page inches, without their order, direction or start. */
export function pathKey(pieces: readonly CurvePiece[], fill: boolean): string {
	const [first] = pieces;
	const closed = distanceBetween(pointOn(first!, 0), pointOn(pieces.at(-1)!, 1)) < 1e-3;
	const around = pieces.every(
		(piece) =>
			piece.kind === 'arc' &&
			first!.kind === 'arc' &&
			distanceBetween(piece.center, first!.center) < 1e-3,
	);
	const kind = fill ? 'area' : 'line';
	if (closed && around) {
		const boxes = pieces.map(boxOf);
		return `${kind} ellipse ${[
			Math.min(...boxes.map((box) => box.minX)),
			Math.min(...boxes.map((box) => box.minY)),
			Math.max(...boxes.map((box) => box.maxX)),
			Math.max(...boxes.map((box) => box.maxY)),
		]
			.map(round)
			.join(' ')}`;
	}
	const segments = pieces.map((piece) => {
		const ends = [pointOn(piece, 0), pointOn(piece, 1)].map((p) => `${round(p.x)},${round(p.y)}`);
		const middle = pointOn(piece, 0.5);
		return `${ends.sort().join(' ')}${piece.kind === 'line' ? '' : ` by ${round(middle.x)},${round(middle.y)}`}`;
	});
	return `${kind} ${segments.sort().join(' | ')}`;
}

/** What every top-level shape of every page draws. */
export async function drawnOutlines(bytes: Uint8Array): Promise<OutlineKeys> {
	const { pkg, pages } = await openEditablePackage(bytes, DEFAULTS, () => {});
	const document = await related(pkg, '', 'document');
	const list = await visioXml(pkg, (await related(pkg, document!, 'pages'))!, 'Pages');
	const result: OutlineKeys = {};
	for (const page of children(list, 'Page')) {
		const id = attribute(page, 'ID')!;
		const root = await visioXml(pkg, pages.get(id)!, 'PageContents');
		const read = (await outlineReaders(pkg, [[id, root]], masterTemplate(pkg), () => {})).get(
			root,
		)!;
		result[attribute(page, 'NameU') ?? id] = shapesOf(root)
			.map((shape) =>
				read
					.every(shape, () => {})
					.flatMap(({ path, transform, fill }) =>
						curveContours(path, transform).map((pieces) => pathKey(pieces, fill === true)),
					)
					.sort()
					.join(' + '),
			)
			.filter(Boolean)
			.sort();
	}
	return result;
}
