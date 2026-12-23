import { parseVmlColor, parseVmlOpacity, withoutPaletteIndex } from '../color/vml-color';
import { parseCssColorHex } from '../text/css-values';
import type { ChartGradientFill } from './gradient-definition';
import type { AttributeReader, DrawingColor, DrawingFill } from './types';

/** A VML colour (`#fc0`, `red`, `#RRGGBB [index]`) as `#RRGGBB`, if it names one. */
export function vmlRgb(raw?: string): string | undefined {
	const value = raw && withoutPaletteIndex(raw);
	if (!value) return;
	const css = parseCssColorHex(value);
	if (css) return `#${css}`;
	const color = parseVmlColor(value);
	return color && /^#[\da-f]{6}$/i.test(color) ? color : undefined;
}

const unit = (n: number) => Math.min(1, Math.max(0, n));
const opacity = (value?: string) => unit(parseVmlOpacity(value ?? '') ?? 1);

function srgb(hex: string, alpha = 1): DrawingColor {
	return {
		kind: 'srgb',
		value: hex.slice(1).toUpperCase(),
		transforms: alpha < 1 ? [{ name: 'alpha', value: String(Math.round(alpha * 100000)) }] : [],
	};
}

export function vmlSolidPaint(
	color: string | null | undefined,
	fallback: string,
	enabled: boolean,
	alpha?: string | null,
): DrawingFill {
	if (!enabled || color?.trim().toLowerCase() === 'none') return { kind: 'none' };
	return { kind: 'solid', color: srgb(vmlRgb(color ?? '') ?? fallback, opacity(alpha ?? '')) };
}

function fraction(input: string): number {
	const magnitude = input.trim().replace(/^[-+]/, '');
	const value = parseVmlOpacity(magnitude.toLowerCase()) ?? 0;
	return unit(value) * (input.trim().startsWith('-') ? -1 : 1);
}

/** A VML fraction (`0.2`, `20%`, `13107f`) that is not negative, or undefined. */
export function vmlShare(value: string): number | undefined {
	const share = parseVmlOpacity(value.trim().toLowerCase());
	return share !== undefined && share >= 0 ? share : undefined;
}

function vector(raw?: string): [number, number] {
	const [x, y] = (raw ?? '').split(',', 2);
	return [unit(fraction(x ?? '')), unit(fraction(y ?? ''))];
}

type Stops = ChartGradientFill['stops'];

/** MS VML Focus: a positive focus repeats Color on the ends, a negative
 * focus repeats Color2. Preserve intermediate stops on both halves. */
function focused(stops: Stops, focus: number): Stops {
	if (!focus) return stops;
	const reverse = stops
		.slice()
		.reverse()
		.map((s) => ({ ...s, position: 100 - s.position }));
	if (Math.abs(focus) === 1) return reverse;
	const first = focus > 0 ? stops : reverse;
	const second = focus > 0 ? reverse : stops;
	const pivot = focus > 0 ? 1 - focus : -focus;
	return [
		...first.map((s) => ({ ...s, position: s.position * pivot })),
		...second.slice(1).map((s) => ({ ...s, position: pivot * 100 + s.position * (1 - pivot) })),
	];
}

/** Read v:fill without depending on the document's XML representation. */
export function readVmlGradient(
	attr: AttributeReader,
	primary?: string,
): ChartGradientFill | undefined {
	const type = attr('type')?.trim().toLowerCase();
	if (type !== 'gradient' && type !== 'gradientradial') return;
	const from = vmlRgb(attr('color')) ?? vmlRgb(primary) ?? '#FFFFFF';
	const to = vmlRgb(attr('color2')) ?? '#FFFFFF';
	const a = opacity(attr('opacity'));
	const b = opacity(attr('opacity2'));
	const stops: Stops = [];
	// Producers use both separators. A comma inside rgb(...) belongs to the color.
	for (const pair of (attr('colors') ?? '').split(/;|,(?=\s*[\d.]+[%f]?\s)/i, 4096)) {
		const match = /^\s*([\d.]+[%f]?)\s+(\S.*)$/i.exec(pair);
		if (!match) continue;
		const color = vmlRgb(match[2]);
		if (!color) continue;
		const t = fraction(match[1]!);
		stops.push({ color, position: t * 100, opacity: a * (1 - t) + b * t });
	}
	stops.sort((x, y) => x.position - y.position);
	if (stops[0]?.position !== 0) stops.unshift({ color: from, position: 0, opacity: a });
	if (stops.at(-1)?.position !== 100) stops.push({ color: to, position: 100, opacity: b });
	if (type === 'gradientradial') {
		const [l, t] = vector(attr('focusposition'));
		const [width, height] = vector(attr('focussize'));
		const r = Math.max(0, 1 - l - width);
		const b = Math.max(0, 1 - t - height);
		return {
			type: 'radial',
			path: 'rect',
			stops,
			fillToRect: { l, t, r, b },
			focalPoint: { x: (1 + l - r) / 2, y: (1 + t - b) / 2 },
		};
	}
	// VML specifies the perpendicular to the blend, counterclockwise.
	const raw = attr('angle')?.trim() ?? '0';
	const angle = Number.parseFloat(raw) / (/fd$/i.test(raw) ? 65536 : 1);
	return {
		type: 'linear',
		angle: (630 - (Number.isFinite(angle) ? angle % 360 : 0)) % 360,
		stops: focused(stops, fraction(attr('focus') ?? '0')),
	};
}

export function vmlGradientPaint(gradient: ChartGradientFill): DrawingFill {
	return {
		kind: 'gradient',
		stops: gradient.stops.map((s) => ({ color: srgb(s.color, s.opacity), position: s.position })),
		...(gradient.path && { path: gradient.path }),
		...(gradient.fillToRect && { fillToRect: gradient.fillToRect }),
		...(gradient.angle !== undefined && { angle: gradient.angle }),
	};
}
