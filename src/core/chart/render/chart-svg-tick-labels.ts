// Tick labels whose axis turns them (`c:txPr/a:bodyPr/@rot`, `@vert`): each label hangs from its
// tick, and the band the axis reserves follows the turned text.
import { chartBodyOrientation, chartTurnFactors, turnedBoxSize } from '../text-orientation';
import { graphemesOf } from '../../text/graphemes';
import { chartStackedTextSvg } from './chart-svg-stacked-text';
import {
	chartFontMetrics,
	chartTextWidth,
	fitChartText,
	type ChartSvgOptions,
} from './chart-svg-text-metrics';
import { n, text } from './chart-svg-util';
import type { ChartAxisView } from './chart-view-axes';

type TextAttributes = NonNullable<Parameters<typeof text>[3]>;

/** The gap between the plot and turned labels. */
export const TURNED_LABEL_GAP = 4;

/** The most of the chart area turned labels may take before they are shortened. */
export const TURNED_LABEL_SHARE = 0.4;

/** The side of the plot the labels are on. */
export type TickLabelSide = 'l' | 'r' | 't' | 'b';

export interface TurnedTickLabels {
	/** How far the labels reach from the axis. */
	depth: number;
	/** The least distance between two ticks that keeps their labels apart. */
	pitch: number;
	/** A label at `along` on the axis, starting at `edge` away from the plot. */
	draw: (along: number, edge: number, label: string) => string;
}

/** The most letters a stacked label shows. */
const MAX_STACKED_LETTERS = 60;

function stackedLabel(label: string, most: number): string {
	// A grapheme is rarely longer than eight code units; the rest of a long label is not drawn.
	const letters = graphemesOf(label.slice(0, most * 8));
	return letters.length > most ? `${letters.slice(0, Math.max(0, most - 1)).join('')}…` : label;
}

/** The labels of an axis that turns or stacks them within `room`; `undefined` for level ones. */
export function turnedTickLabels(
	axis: ChartAxisView | undefined,
	labels: readonly string[],
	side: TickLabelSide,
	room: number,
	attrs: TextAttributes,
	options: ChartSvgOptions = {},
	/** Where a slanted label under or over the plot has to end: the edges of the chart. */
	frameWidth = Infinity,
): TurnedTickLabels | undefined {
	const orientation = chartBodyOrientation(axis?.source.txPr);
	if (!orientation || (!orientation.angle && !orientation.stacked)) return undefined;
	const { angle, stacked } = orientation;
	const below = side === 'b' || side === 't';
	const size = attrs.size ?? 10;
	const font = chartFontMetrics(attrs, options);
	const lineHeight = font ? font.ascent + font.descent : size * 1.22;
	const outward = side === 'l' || side === 't' ? -1 : 1;
	const longest = Math.max(1, room);
	if (stacked) {
		// One column per label: what the room cannot hold is cut as a turned label is.
		const letters = Math.max(1, Math.floor((below ? longest : Infinity) / lineHeight));
		const stack = (label: string) => {
			const shown = stackedLabel(label, Math.min(letters, MAX_STACKED_LETTERS));
			return chartStackedTextSvg([[{ text: shown, attrs }]], Infinity, options, stacked, 1);
		};
		let width = 0;
		let height = 0;
		for (const label of labels) {
			const box = stack(label);
			if (!box) continue;
			width = Math.max(width, box.width);
			height = Math.max(height, box.height);
		}
		return {
			depth: below ? height : width,
			pitch: below ? width : height,
			draw: (along, edge, label) => {
				const box = stack(label);
				if (!box) return '';
				const x = below ? along - box.width / 2 : outward < 0 ? edge - box.width : edge;
				const y = below ? (outward < 0 ? edge - box.height : edge) : along - box.height / 2;
				return `<g transform="translate(${n(x)} ${n(y)})" data-chart-tick-label="stacked">${box.markup}</g>`;
			},
		};
	}
	const { cos, sin } = chartTurnFactors(angle);
	const away = below ? sin : cos;
	const across = below ? cos : sin;
	const textRoom = away ? Math.max(size, (longest - lineHeight * across) / away) : Infinity;
	let width = 0;
	for (const label of labels) width = Math.max(width, chartTextWidth(label, attrs, options));
	width = Math.min(width, textRoom);
	const box = turnedBoxSize(width, lineHeight, angle);
	const radians = (angle * Math.PI) / 180;
	// Which end of the text meets the axis: the start when it reads away from the plot.
	const reading = (below ? Math.sin(radians) : Math.cos(radians)) * outward;
	const anchor = away < 1e-3 ? 'middle' : reading > 0 ? 'start' : 'end';
	const baseline = font ? (font.ascent - font.descent) / 2 : size * 0.3;
	// The corner of the text box nearest the plot touches `edge`.
	const inset = (outward * lineHeight * across) / 2;
	return {
		depth: below ? box.height : box.width,
		// Slanted neighbours clear each other by the line height, measured along the axis.
		pitch: Math.min(below ? box.width : box.height, away ? lineHeight / away : Infinity),
		draw: (along, edge, label) => {
			const x = below ? along : edge + inset;
			const y = below ? edge + inset : along;
			// A slanted label runs sideways too, so one near the edge of the chart has less room.
			const sideways = Math.cos(radians) * (anchor === 'end' ? -1 : 1);
			const reach =
				below && away && across > 1e-3
					? Math.max(size, (sideways < 0 ? along : frameWidth - along) / across)
					: Infinity;
			const fitted = fitChartText(label, Math.min(textRoom, reach), attrs, options);
			const shown = text(0, baseline, fitted, {
				...attrs,
				anchor,
			});
			return `<g transform="translate(${n(x)} ${n(y)}) rotate(${n(angle)})" data-chart-tick-label="turned">${shown}</g>`;
		},
	};
}

/** The labels of `ticks`, leaving out each one that would run into the label before it. */
export function turnedTickLabelsSvg(
	turned: TurnedTickLabels,
	ticks: readonly { along: number; label: string }[],
	edge: number,
): string {
	let last = -Infinity;
	return ticks
		.map(({ along, label }) => {
			if (Math.abs(along - last) < turned.pitch) return '';
			last = along;
			return turned.draw(along, edge, label);
		})
		.join('');
}
