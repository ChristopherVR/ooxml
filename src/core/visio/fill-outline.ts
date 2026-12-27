/**
 * The outline that Visio 16 fills for the path of one geometry section (`fill-gaps-native.md`,
 * `fill-ellipse-gaps-native.md`). A MoveTo in the middle lifts the pen for the line only: the fill
 * goes straight on to it, so that two opposite sides fill the whole box between them. An ellipse
 * (a part closed with `Z`) ends the outline before it, and what follows goes on from where the
 * ellipse starts.
 *
 * A part that ends where it starts is written as an outline of its own: with the even-odd rule the
 * area is the same, and no edge runs to it and back for a glow or an extrusion to follow.
 */
export function visioFillOutline(path: string): string {
	if (!path.startsWith('M') || !path.includes('M', 1)) return path;
	const result: string[] = [];
	/** The outline being joined, up to three different points it goes to, and whether it has lines. */
	let joined = '',
		start: Point = [NaN, NaN],
		corners: Point[] = [],
		drawn = false;
	const finish = () => {
		// Between fewer than three points there is no area.
		if (drawn || corners.length > 2) result.push(`${joined} Z`);
	};
	for (const part of path.split(/(?=M)|(?<=Z)/)) {
		const text = part.trim();
		if (!text) continue;
		const moved = text.startsWith('M');
		const body = moved ? text.replace(MOVE, '').trim() : text;
		if (moved) start = pointOf(MOVE.exec(text)?.[0]);
		const closed = text.endsWith('Z');
		if (closed) {
			finish();
			result.push(moved ? text : `M ${start.join(' ')} ${text}`);
			joined = `M ${start.join(' ')}`;
			corners = [start];
			drawn = false;
			continue;
		}
		if (moved) joined += `${joined ? ' L' : 'M'} ${start.join(' ')}`;
		if (body && moved && same(start, pointOf(body))) result.push(`${text} Z`);
		else if (body) {
			joined += ` ${body}`;
			drawn = true;
		}
		if (moved && corners.length < 3 && !corners.some((corner) => same(corner, start)))
			corners.push(start);
	}
	finish();
	return result.join(' ');
}

type Point = readonly [number, number];
const MOVE = /^M\s*\S+\s+[^\sA-Z]+/;
/** The last point in path data, which every command ends with. */
const pointOf = (text = ''): Point => {
	const numbers = text.slice(-80).split(/[\sA-Z]+/);
	return [Number(numbers.at(-2)), Number(numbers.at(-1))];
};
const same = (a: Point, b: Point) => Math.abs(a[0] - b[0]) < 1e-8 && Math.abs(a[1] - b[1]) < 1e-8;

/** Path data with every open outline closed, as it is filled: Visio's glow follows that edge too. */
export const closedOutline = (path: string): string =>
	path
		.split(/(?=M)/)
		.map((part) => {
			const text = part.trimEnd();
			const closed = text.endsWith('Z') || same(pointOf(MOVE.exec(text)?.[0]), pointOf(text));
			return closed ? text : `${text} Z`;
		})
		.join(' ');
