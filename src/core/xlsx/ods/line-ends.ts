// Arrowheads and dashes of lines, read; `write-line-ends.ts` writes them. OpenDocument names a
// `draw:marker` (ODF 1.3 Part 3, 16.40) or a `draw:stroke-dash` (16.41) that stands with the named
// styles; DrawingML has five kinds of end in three widths and lengths and a list of dash presets.
import { DASH_PRESETS, dashPatternUnits } from '../../drawingml/dash-pattern';
import type { DrawingLine, DrawingLineEnd } from '../../drawingml/types';
import { NS, attr, intAttr, lengthToPoints } from './odf';

/** Line end sizes in line widths. */
export const LINE_END_SIZES: readonly (readonly [string, number])[] = [
	['sm', 2],
	['med', 3],
	['lg', 5],
];
const nearestSize = (widths: number) =>
	LINE_END_SIZES.reduce((best, size) =>
		Math.abs(size[1] - widths) < Math.abs(best[1] - widths) ? size : best,
	)[0];

const OWN_NAME = /^xl-(triangle|stealth|arrow|diamond|oval)-(sm|med|lg)-(sm|med|lg)$/;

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
	const preset = DASH_PRESETS.find((name) => same(dashPatternUnits(name)!));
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
