import { cachedFillPattern } from './fill-pattern';
import type { VisioPatternPaint, VisioStyle } from './model';
import { spend, type PatternBudget } from './custom-pattern-budget';
import { outlines, type Outline, type Placement } from './custom-pattern-outline';
import type { PatternItem, PatternSource } from './custom-pattern-source';
import { classicGradient, fittedGradient } from './custom-pattern-gradient';
import { paintedStops } from './custom-pattern-use';
import { number } from './sheet';
import { visioOutlineSvgBytes } from './ui/svg-estimate';

export interface Ink {
	color: string;
	opacity: number;
}
/** What a pattern takes from the shape that uses it. */
export interface PatternInks {
	/** Stands in for black. */
	black: Ink;
	/** Stands in for a white fill, in a fill pattern only. */
	white?: Ink;
	/** The width of a pen without one of its own; 0 is the thinnest line. */
	pen: number;
	/** Drawing inches to page inches, which sizes the classic gradients of a pattern. */
	pageScale: number;
	/** Called when an item cannot be drawn as Visio does. */
	approximate: () => void;
}

const BLACK = '#000000';
const recolor = (ink: Ink, inks: PatternInks, fill: boolean): Ink => {
	// A black with a transparency of its own keeps its colour.
	if (ink.opacity < 1) return ink;
	const color = ink.color.toLowerCase();
	if (color === BLACK) return inks.black;
	return fill && inks.white && color === '#ffffff' ? inks.white : ink;
};

function itemPaints(
	item: PatternItem,
	parts: readonly Outline[],
	inks: PatternInks,
): VisioPatternPaint[] {
	const { style, fill, stroke } = item;
	const inside = recolor({ color: style.fill, opacity: style.fillOpacity }, inks, true);
	const pen = recolor({ color: style.lineColor, opacity: style.lineOpacity }, inks, false);
	const base: VisioStyle = {
		fill: fill ? inside.color : 'none',
		fillOpacity: inside.opacity,
		lineColor: pen.color,
		lineOpacity: pen.opacity,
		lineWidth: style.lineWidth || inks.pen,
		...(style.lineCap === undefined ? {} : { lineCap: style.lineCap }),
		linePattern: stroke ? style.linePattern : 0,
		...(style.lineDash && stroke ? { lineDash: style.lineDash } : {}),
		...(style.lineDashDotLength && stroke ? { lineDashDotLength: style.lineDashDotLength } : {}),
		startArrow: 0,
		endArrow: 0,
	};
	const rule = item.evenOdd ? { evenOdd: true } : {};
	const all = { path: parts.map((part) => part.path).join(''), ...rule, style: base };
	if (!fill) return [all];
	const index = style.fillPatternIndex ?? 1;
	const own = style.fillGradient;
	if (own) {
		const classic =
			index >= 25 && index <= 40 && number(item.cells, 'FillGradientEnabled', 0) !== 1;
		const painted = classic
			? classicGradient(item, parts, inks.pageScale, (stop) => recolor(stop, inks, true))
			: fittedGradient(item, own, parts);
		return (painted ?? [{ parts }]).map(({ parts: some, gradient, color, approximate }) => {
			if (approximate) inks.approximate();
			return {
				path: some.map((part) => part.path).join(''),
				...rule,
				style: {
					...base,
					...(classic && painted ? { fillOpacity: 1 } : {}),
					...(gradient ? { fillGradient: gradient } : {}),
					...(color ? { fill: color.color, fillOpacity: color.opacity } : {}),
				},
			};
		});
	}
	if (!style.fillPattern) return [all];
	const ink = (name: string) =>
		recolor(
			{
				color: name === 'FillForegnd' ? style.fill : (style.fillBackgroundColor ?? '#ffffff'),
				opacity: 1,
			},
			inks,
			true,
		).color;
	const hatch = cachedFillPattern(item.cells, ink) ?? style.fillPattern;
	return [{ ...all, style: { ...base, fillPattern: hatch } }];
}
/** The paints of a pattern at the given places, lowest first. */
export function patternPaints(
	source: PatternSource,
	places: readonly Placement[],
	inks: PatternInks,
	budget: PatternBudget,
	/** Repeats that overlap are painted one after the other. */
	overlapping = false,
): VisioPatternPaint[] {
	if (!places.length || !source.items.length) return [];
	const moved = places.filter((place) => 'matrix' in place).length;
	spend(budget, 'nodes', moved * source.nodes);
	const parts = source.items.map((item) => outlines(item, places, budget));
	const paints: VisioPatternPaint[] = [];
	const add = (item: PatternItem, some: readonly Outline[]) => {
		for (const paint of itemPaints(item, some, inks)) {
			charge(paint, budget);
			paints.push(paint);
		}
	};
	if (overlapping && source.items.length > 1 && places.length * source.items.length <= 1000)
		for (let i = 0; i < places.length; i++)
			for (const [index, item] of source.items.entries()) add(item, [parts[index]![i]!]);
	else for (const [index, item] of source.items.entries()) add(item, parts[index]!);
	return paints;
}

/** Counts one outline towards every limit of the page and the drawing. */
export function charge(paint: VisioPatternPaint, budget: PatternBudget): void {
	const stops = paintedStops(paint.style.fillGradient);
	spend(budget, 'paints', 1);
	spend(budget, 'characters', paint.path.length);
	spend(budget, 'stops', stops);
	spend(budget, 'output', 1024 + visioOutlineSvgBytes(paint.style, [paint]));
	budget.chargeHeap(1500 + stops * 100 + paint.path.length * 2);
}
