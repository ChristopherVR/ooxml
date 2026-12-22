// Its own module: only the deck export needs it, which is loaded on demand.
import type { DefineSvg } from './svg-reflection';
import { svgAttributes as attrs } from './svg-xml';

type Paint = Record<string, string | number | undefined>;

export interface SvgCompoundLine {
	/** `a:ln/@cmpd`. */
	compound: string | undefined;
	width: number;
	box: { width: number; height: number };
	/** An open path has no side that is always the outer one. */
	path: 'closed' | 'open' | 'straight';
	/** The path of the line, painted. With `ends`, its arrow heads are drawn too. */
	draw: (paint: Paint, ends?: boolean) => string;
	/** The attributes of the plain line. */
	stroke: Paint;
	define: DefineSvg;
}

/** The share of the line between its strands (`compound-line.ts` in `drawingml` has the bands). */
const SYMMETRIC: Readonly<Record<string, readonly [gap: number, middle: number]>> = {
	dbl: [1 / 3, 0],
	tri: [2 / 3, 1 / 3],
};

/**
 * A compound line as the plain line with the gaps between its strands masked out, so that they
 * follow any path. `undefined` when this cannot be drawn: one strand wider than the other on a
 * path that is neither closed nor straight.
 */
export function drawCompoundLine(line: SvgCompoundLine): string | undefined {
	const { compound = '', width, box, path, draw, stroke, define } = line;
	const cap = stroke['stroke-linecap'];
	const paint = (color: string, share: number): Paint => ({
		fill: 'none',
		stroke: color,
		'stroke-width': share * width,
		'stroke-linecap': cap,
		'stroke-linejoin': stroke['stroke-linejoin'],
	});
	const symmetric = Object.hasOwn(SYMMETRIC, compound) ? SYMMETRIC[compound] : undefined;
	let gaps: string;
	if (symmetric) {
		const [gap, middle] = symmetric;
		gaps = draw(paint('#000', gap)) + (middle ? draw(paint('#fff', middle)) : '');
	} else if (compound !== 'thickThin' && compound !== 'thinThick') {
		return undefined;
	} else if (path === 'straight') {
		// The first strand lies to the left of the direction of travel, the gap 0.2 widths off centre.
		const long = Math.hypot(box.width, box.height);
		if (!(long > 0)) return undefined;
		const off = ((compound === 'thickThin' ? 0.2 : -0.2) * width) / long;
		gaps = `<g${attrs({ transform: `translate(${-box.height * off} ${box.width * off})` })}>${draw(paint('#000', 0.2))}</g>`;
	} else if (path === 'closed') {
		// The first strand of a closed outline is the outer one.
		const band = draw(paint('#000', 0.6)) + draw(paint('#fff', 0.2));
		if (compound === 'thinThick') gaps = band + draw({ fill: '#fff', stroke: 'none' });
		else {
			const inside = define(
				(id) =>
					`<clipPath${attrs({ id })}>${draw({ fill: '#000', 'clip-rule': 'evenodd' })}</clipPath>`,
			);
			gaps = `<g${attrs({ 'clip-path': `url(#${inside})` })}>${band}</g>`;
		}
	} else return undefined;
	const reach = 5 * width;
	const region = {
		x: -reach,
		y: -reach,
		width: box.width + 2 * reach,
		height: box.height + 2 * reach,
	};
	const mask = define(
		(id) =>
			`<mask${attrs({ id, maskUnits: 'userSpaceOnUse', ...region })}><rect${attrs({ ...region, fill: '#fff' })}/>${gaps}</mask>`,
	);
	return (
		`<g${attrs({ mask: `url(#${mask})` })}>${draw({ fill: 'none', ...stroke })}</g>` +
		// Arrow heads are solid: they are drawn over the strands.
		(path === 'closed' ? '' : draw({ fill: 'none', 'stroke-width': width }, true))
	);
}
