// The markers and dashes that a saved file names for the ends and dashes of its lines. Only saving
// loads this: `line-ends.ts` reads them back.
import { dashPatternUnits } from '../../drawingml/dash-pattern';
import type { DrawingLine, DrawingLineEnd } from '../../drawingml/types';
import { LINE_END_SIZES } from './line-ends';

const sizeOf = (size: string | undefined) =>
	LINE_END_SIZES.find(([name]) => name === size) ?? LINE_END_SIZES[1]!;

/** The outline of each kind in a box `w` wide and `h` long, pointing up. */
const OUTLINES: Readonly<Record<string, (w: number, h: number) => string>> = {
	triangle: (w, h) => `M${w / 2} 0L${w} ${h} 0 ${h}Z`,
	stealth: (w, h) => `M${w / 2} 0L${w} ${h} ${w / 2} ${h * 0.7} 0 ${h}Z`,
	arrow: (w, h) =>
		`M${w / 2} 0L${w} ${h * 0.8} ${w * 0.8} ${h} ${w / 2} ${h * 0.4} ${w * 0.2} ${h} 0 ${h * 0.8}Z`,
	diamond: (w, h) => `M${w / 2} 0L${w} ${h / 2} ${w / 2} ${h} 0 ${h / 2}Z`,
	oval(w, h) {
		// Four curves; 0.5523 is the usual distance of their control points.
		const [x, y] = [w / 2, h / 2];
		const [dx, dy] = [x * 0.5523, y * 0.5523].map((value) => Number(value.toFixed(2))) as [
			number,
			number,
		];
		return `M${x} 0C${x + dx} 0 ${w} ${y - dy} ${w} ${y}C${w} ${y + dy} ${x + dx} ${h} ${x} ${h}C${x - dx} ${h} 0 ${y + dy} 0 ${y}C0 ${y - dy} ${x - dx} 0 ${x} 0Z`;
	},
};

/** Whether a line ends in something. */
export const hasLineEnd = (end: DrawingLineEnd | undefined): boolean =>
	!!end?.type && end.type !== 'none';

/** The markers and dashes a file uses, for its named styles. */
export class LineStyles {
	private readonly markers = new Map<string, string>();
	private readonly dashes = new Map<string, string>();

	/** The graphic properties for the ends of a line, or undefined for a kind that is not known. */
	ends(line: DrawingLine, widthPt: number): string | undefined {
		let props = '';
		for (const [end, side] of [
			[line.headEnd, 'start'],
			[line.tailEnd, 'end'],
		] as const) {
			if (!hasLineEnd(end) || !end?.type) continue;
			if (!Object.hasOwn(OUTLINES, end.type)) return undefined;
			const [width, across] = sizeOf(end.width);
			const [length, along] = sizeOf(end.length);
			const name = `xl-${end.type}-${width}-${length}`;
			const [w, h] = [across * 100, along * 100];
			this.markers.set(
				name,
				`<draw:marker draw:name="${name}" svg:viewBox="0 0 ${w} ${h}" svg:d="${OUTLINES[end.type]!(w, h)}"/>`,
			);
			// These two lie on the end of the line, the others reach it with their point.
			const centred = end.type === 'oval' || end.type === 'diamond';
			props += ` draw:marker-${side}="${name}" draw:marker-${side}-width="${Number((across * widthPt).toFixed(3))}pt" draw:marker-${side}-center="${centred}"`;
		}
		return props;
	}

	/** The graphic properties of a dashed line, or undefined for a pattern ODF cannot hold. */
	dash(line: DrawingLine): string | undefined {
		const units = lineDash(line);
		if (!units) return line.dash && line.dash !== 'solid' ? undefined : ' draw:stroke="solid"';
		const attributes = dashAttributes(units);
		if (!attributes) return undefined;
		let name = this.dashes.get(attributes);
		if (!name) this.dashes.set(attributes, (name = `xl-dash-${this.dashes.size + 1}`));
		return ` draw:stroke="dash" draw:stroke-dash="${name}"`;
	}

	/** The definitions, which belong in `office:styles`. */
	get named(): string {
		return (
			[...this.markers.values()].join('') +
			[...this.dashes]
				.map(
					([attributes, name]) =>
						`<draw:stroke-dash draw:name="${name}" draw:style="rect"${attributes}/>`,
				)
				.join('')
		);
	}
}

/** Dash and gap lengths in line widths. */
const lineDash = ({ dash, customDash }: DrawingLine): readonly number[] | undefined =>
	dashPatternUnits(customDash?.length ? 'custom' : dash, customDash);

/** Some dashes of one length and then some of another, with one distance between all of them. */
function dashAttributes(units: readonly number[]): string | undefined {
	const dashes = units.filter((_, i) => i % 2 === 0);
	const gaps = units.filter((_, i) => i % 2 === 1);
	const [first] = dashes;
	if (first === undefined || gaps.some((gap) => gap !== gaps[0])) return undefined;
	const change = dashes.findIndex((length) => length !== first);
	const [ones, twos] = change < 0 ? [dashes, []] : [dashes.slice(0, change), dashes.slice(change)];
	if (twos.some((length) => length !== twos[0])) return undefined;
	const percent = (value: number) => `${Number((value * 100).toFixed(3))}%`;
	const group = (n: 1 | 2, list: readonly number[]) =>
		list.length
			? ` draw:dots${n}="${list.length}" draw:dots${n}-length="${percent(list[0]!)}"`
			: '';
	return `${group(1, ones)}${group(2, twos)} draw:distance="${percent(gaps[0] ?? 0)}"`;
}
