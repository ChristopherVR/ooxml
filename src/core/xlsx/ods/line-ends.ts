// Arrowheads and dashes of lines. OpenDocument names a `draw:marker` (ODF 1.3 Part 3, 16.40) or a
// `draw:stroke-dash` (16.41) that stands with the named styles; DrawingML has five kinds of end in
// three widths and lengths and a list of dash presets.
import { dashPatternUnits } from '../../drawingml/dash-pattern';
import type { DrawingLine, DrawingLineEnd } from '../../drawingml/types';
import { NS, attr, intAttr, lengthToPoints } from './odf';

/** Line end sizes in line widths. */
const SIZES: readonly (readonly [string, number])[] = [
	['sm', 2],
	['med', 3],
	['lg', 5],
];
const sizeOf = (size: string | undefined) => SIZES.find(([name]) => name === size) ?? SIZES[1]!;
const nearestSize = (widths: number) =>
	SIZES.reduce((best, size) =>
		Math.abs(size[1] - widths) < Math.abs(best[1] - widths) ? size : best,
	)[0];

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
const OWN_NAME = /^xl-(triangle|stealth|arrow|diamond|oval)-(sm|med|lg)-(sm|med|lg)$/;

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

const PRESETS = [
	'dash',
	'dot',
	'lgDash',
	'dashDot',
	'lgDashDot',
	'lgDashDotDot',
	'sysDash',
	'sysDot',
	'sysDashDot',
	'sysDashDotDot',
];
/** Dashes of one kind and line widths taken from a file. */
const MAX_DOTS = 8;
const MAX_UNITS = 1_000;

/** The dash a `draw:stroke-dash` describes for a line of this width; a preset when it is one. */
export function readDash(
	el: Element | undefined,
	widthPt: number,
): Pick<DrawingLine, 'dash' | 'customDash'> | undefined {
	if (!el) return undefined;
	const length = (key: string): number | undefined => {
		const raw = attr(el, NS.draw, key)?.trim();
		// Without a length a dot is as long as the line is wide.
		if (raw === undefined) return 1;
		const part = /^(\d+(?:\.\d+)?)%$/.exec(raw);
		const units = part ? Number(part[1]) / 100 : (lengthToPoints(raw) ?? NaN) / widthPt;
		return units >= 0 && units <= MAX_UNITS ? Number(units.toFixed(5)) : undefined;
	};
	const gap = length('distance');
	const units: number[] = [];
	for (const n of [1, 2]) {
		const count = intAttr(el, NS.draw, `dots${n}`, 0);
		const dash = count ? length(`dots${n}-length`) : 0;
		if (gap === undefined || dash === undefined || count > MAX_DOTS) return undefined;
		for (let i = 0; i < count; i++) units.push(dash, gap);
	}
	if (!units.some(Boolean)) return undefined;
	const same = (other: readonly number[]) =>
		other.length === units.length && other.every((v, i) => Math.abs(v - units[i]!) < 0.01);
	const preset = PRESETS.find((name) => same(dashPatternUnits(name)!));
	if (preset) return { dash: preset };
	const custom = [];
	for (let i = 0; i < units.length; i += 2)
		custom.push({
			dash: Math.round(units[i]! * 100_000),
			space: Math.round(units[i + 1]! * 100_000),
		});
	return { customDash: custom };
}

/**
 * An end of a line from its marker. One this library did not name is read as a triangle of about
 * its size, and `other` is called.
 */
export function readLineEnd(
	name: string | undefined,
	marker: Element | undefined,
	width: string | undefined,
	linePt: number,
	other: () => void,
): DrawingLineEnd | undefined {
	if (!name) return undefined;
	const own = OWN_NAME.exec(name);
	if (own) return { type: own[1]!, width: own[2]!, length: own[3]! };
	other();
	const across = (lengthToPoints(width) ?? NaN) / linePt;
	if (!(across > 0)) return { type: 'triangle' };
	const box =
		attr(marker, NS.svg, 'viewBox')
			?.trim()
			.split(/[\s,]+/)
			.map(Number) ?? [];
	const ratio = box.length === 4 && box[2]! > 0 && box[3]! > 0 ? box[3]! / box[2]! : 1;
	return { type: 'triangle', width: nearestSize(across), length: nearestSize(across * ratio) };
}
