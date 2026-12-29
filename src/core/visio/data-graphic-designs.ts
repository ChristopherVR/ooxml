import { isVisioDataGraphicDesign, type VisioDataGraphicDesign } from './data-graphic-design-names';
import type { NativeDataGraphicKind } from './data-graphic-masters';

/** A coordinate: shares of the callout's width and height, and of the width its value fills. */
export interface CalloutLength {
	width?: number;
	height?: number;
	filled?: number;
}
/** One path of a callout: a closed area, or the line it is `open` as. */
export interface CalloutPath {
	points: readonly (readonly [x: CalloutLength, y: number])[];
	open?: true;
	noFill?: true;
	noLine?: true;
	/** The path is seen from this share of the range up, and below the next one. */
	from?: number;
	below?: number;
}
export interface CalloutDesign {
	/** The callout master's name in the drawing. */
	name: string;
	uniqueId: string;
	paths: readonly CalloutPath[];
	line?: string;
	fill?: string;
	/** The fill is red, amber or green by the share of the range. */
	rated?: true;
}

const num = (value: number) => Number(value.toPrecision(10));
const x = (width: number): CalloutLength => ({ width: num(width) });
const box = (
	left: number,
	right: number,
	top: number,
	more: Omit<CalloutPath, 'points'> = {},
	bottom = 0,
): CalloutPath => ({
	points: [
		[x(left), bottom],
		[x(right), bottom],
		[x(right), top],
		[x(left), top],
	],
	...more,
});
const range = (count: number) => Array.from({ length: count }, (_, index) => index);

/**
 * The designs beside the three this package began with (`NATIVE_CALLOUTS`). They are drawn here,
 * not copied from the masters of Visio's stencil of callouts.
 */
export const CALLOUT_DESIGNS: Readonly<
	Record<Exclude<VisioDataGraphicDesign, 'box' | 'bar' | 'circle'>, CalloutDesign>
> = {
	plain: {
		name: 'Plain text',
		uniqueId: '{4F0C7A21-0011-0000-8E40-00608CF305B2}',
		paths: [box(0, 1, 1, { noFill: true, noLine: true })],
	},
	underline: {
		name: 'Underlined text',
		uniqueId: '{4F0C7A21-0012-0000-8E40-00608CF305B2}',
		line: '#7f7f7f',
		paths: [
			{
				points: [
					[x(0), 0],
					[x(1), 0],
				],
				open: true,
				noFill: true,
			},
		],
	},
	steps: {
		name: 'Step bar',
		uniqueId: '{4F0C7A21-0021-0000-8E40-00608CF305B2}',
		line: '#7f7f7f',
		fill: '#2e75b6',
		paths: [
			...range(5).map((step) => box(step * 0.21, step * 0.21 + 0.16, 1, { noFill: true })),
			...range(5).map((step) =>
				box(step * 0.21, step * 0.21 + 0.16, 1, { noLine: true, from: num(step * 0.2 + 0.1) }),
			),
		],
	},
	slider: {
		name: 'Slider',
		uniqueId: '{4F0C7A21-0022-0000-8E40-00608CF305B2}',
		line: '#7f7f7f',
		fill: '#2e75b6',
		paths: [
			{
				points: [
					[x(0), 0.5],
					[x(1), 0.5],
				],
				open: true,
				noFill: true,
			},
			{
				points: [
					[{ filled: 1, height: -0.5 }, 0.5],
					[{ filled: 1 }, 0],
					[{ filled: 1, height: 0.5 }, 0.5],
					[{ filled: 1 }, 1],
				],
				noLine: true,
			},
		],
	},
	arrow: {
		name: 'Arrow icons',
		uniqueId: '{4F0C7A21-0031-0000-8E40-00608CF305B2}',
		rated: true,
		paths: [
			{
				points: [
					[x(0), 0],
					[x(1), 0],
					[x(0.5), 1],
				],
				noLine: true,
				from: 0.6667,
			},
			{
				points: [
					[x(0), 0],
					[x(1), 0.5],
					[x(0), 1],
				],
				noLine: true,
				from: 0.3333,
				below: 0.6667,
			},
			{
				points: [
					[x(0), 1],
					[x(1), 1],
					[x(0.5), 0],
				],
				noLine: true,
				below: 0.3333,
			},
		],
	},
	signal: {
		name: 'Signal icons',
		uniqueId: '{4F0C7A21-0032-0000-8E40-00608CF305B2}',
		line: '#7f7f7f',
		fill: '#404040',
		paths: [
			...range(4).map((bar) => box(bar * 0.27, bar * 0.27 + 0.19, (bar + 1) / 4, { noFill: true })),
			...range(4).map((bar) =>
				box(bar * 0.27, bar * 0.27 + 0.19, (bar + 1) / 4, {
					noLine: true,
					from: bar * 0.25 + 0.125,
				}),
			),
		],
	},
};

/** The design a callout has when its cells name none, or none that its kind has. */
export const calloutDesign = (
	kind: NativeDataGraphicKind,
	design: string | undefined,
): CalloutDesign | undefined =>
	isVisioDataGraphicDesign(kind, design) && Object.hasOwn(CALLOUT_DESIGNS, design)
		? CALLOUT_DESIGNS[design as keyof typeof CALLOUT_DESIGNS]
		: undefined;

const terms = (parts: readonly (readonly [number | undefined, string])[]) =>
	parts
		.filter((part): part is [number, string] => part[0] !== undefined)
		.map(([share, name], index) => `${index && share >= 0 ? '+' : ''}${name}*${share}`)
		.join('') || 'Width*0';

/**
 * The Geometry sections of a design. The master holds the formulas; an instance inherits them and
 * keeps the values Visio would work out for its size and share.
 */
export function designGeometry(
	design: CalloutDesign,
	size: { width: number; height: number },
	share: number,
	instance: boolean,
): string {
	const cell = (name: string, value: number, formula?: string) =>
		instance && formula === undefined
			? ''
			: `<Cell N='${name}' V='${num(value)}'${
					formula === undefined ? '' : ` F='${instance ? 'Inh' : formula}'`
				}/>`;
	return design.paths
		.map((path, section) => {
			const hidden =
				(path.from !== undefined && share < path.from) ||
				(path.below !== undefined && share >= path.below);
			const tests = [
				...(path.from === undefined ? [] : [`User.PercentFilled&lt;${path.from}`]),
				...(path.below === undefined ? [] : [`User.PercentFilled&gt;=${path.below}`]),
			];
			const noShow = tests.length > 1 ? `OR(${tests.join(',')})` : tests[0];
			const points = path.open ? path.points : [...path.points, path.points[0]!];
			const rows = points
				.map(([across, up], index) => {
					const at =
						(across.width ?? 0) * size.width +
						(across.height ?? 0) * size.height +
						(across.filled ?? 0) * size.width * share;
					const formula = terms([
						[across.width, 'Width'],
						[across.filled, 'Width*User.PercentFilled'],
						[across.height, 'Height'],
					]);
					return `<Row T='${index ? 'LineTo' : 'MoveTo'}' IX='${index + 1}'>${cell('X', at, formula)}${cell('Y', up * size.height, `Height*${up}`)}</Row>`;
				})
				.join('');
			return (
				`<Section N='Geometry' IX='${section}'>${cell('NoFill', path.noFill ? 1 : 0)}${cell('NoLine', path.noLine ? 1 : 0)}` +
				`${cell('NoShow', hidden ? 1 : 0, noShow)}${cell('NoSnap', 0)}${rows}</Section>`
			);
		})
		.join('');
}
