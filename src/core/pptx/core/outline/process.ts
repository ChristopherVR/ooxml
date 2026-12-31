/**
 * The steps of a process or timeline as editable shapes: a row of numbered markers joined by
 * connectors with the text under each, or a list down the slide when the text needs the width.
 * Steps that all carry a date become a timeline, with the date in place of the number.
 *
 * @module outline/process
 */
import type { OutlineStep } from '../../../automation/outline-slide';
import type { SlideBuilder } from '../builders/sdk/SlideBuilder';
import type { TextSegmentInput } from '../builders/sdk/types';
import type { PptxThemeColorRef } from '../types/color-ref';
import { designColor } from './chart';
import { ink } from './deck-decor';
import type { DeckDesign, Frame } from './deck-design-types';
import { GRID } from './deck-grid';
import { blocksHeight, PX_PER_PT, type TextBlock } from './fit';

/** Sizes of step titles and details, points. */
const SIZES = [
	[24, 18],
	[22, 18],
	[20, 16],
	[18, 16],
	[18, 14],
] as const;
const MARKER = 56;
const DOT = 24;
const GAP = 32;

interface Placement {
	marker: Frame;
	text: Frame;
	sizes: readonly [number, number];
}

const blocksOf = (step: OutlineStep, [title, detail]: readonly [number, number]): TextBlock[] => [
	...(step.when ? [{ text: step.when, size: 16, bold: true }] : []),
	{ text: step.title, size: title, bold: true, before: step.when ? 6 : 0 },
	...(step.detail ? [{ text: step.detail, size: detail, before: 6 }] : []),
];

/** A row of steps, or `undefined` when their text does not fit under the markers. */
function inRow(steps: readonly OutlineStep[], marker: number): Placement[] | undefined {
	const width = (GRID.width - GAP * (steps.length - 1)) / steps.length;
	const room = GRID.height - marker - 24;
	for (const sizes of SIZES) {
		const heights = steps.map((step) => blocksHeight(blocksOf(step, sizes), width));
		if (heights.some((height) => height === undefined || height > room)) continue;
		const height = Math.max(...heights.map(Number));
		// Slightly above the middle, where a short row looks settled.
		const top = Math.round(GRID.top + (room - height) * 0.36);
		return steps.map((_, i) => {
			const x = GRID.left + i * (width + GAP);
			return {
				sizes,
				marker: { x, y: top, width: marker, height: marker },
				text: { x, y: top + marker + 24, width, height: Math.ceil(height) },
			};
		});
	}
	return undefined;
}

/** Steps under each other, in two columns from four steps on. */
function inColumns(steps: readonly OutlineStep[], marker: number): Placement[] | undefined {
	const columns = steps.length > 3 ? 2 : 1;
	const rows = Math.ceil(steps.length / columns);
	const cell = {
		width: (GRID.width - GAP * 2 * (columns - 1)) / columns,
		height: (GRID.height - GAP * (rows - 1)) / rows,
	};
	const inset = marker + 24;
	for (const sizes of SIZES) {
		const width = cell.width - inset;
		if (
			steps.some((step) => {
				const height = blocksHeight(blocksOf(step, sizes), width);
				return height === undefined || height > cell.height;
			})
		)
			continue;
		return steps.map((_, i) => {
			const x = GRID.left + Math.floor(i / rows) * (cell.width + GAP * 2);
			const y = GRID.top + (i % rows) * (cell.height + GAP);
			return {
				sizes,
				marker: { x, y, width: marker, height: marker },
				text: { x: x + inset, y, width, height: cell.height },
			};
		});
	}
	return undefined;
}

export function addSteps(
	builder: SlideBuilder,
	steps: readonly OutlineStep[],
	design: DeckDesign,
	where: string,
): void {
	const dated = steps.every((step) => step.when);
	const marker = dated ? DOT : MARKER;
	const row = inRow(steps, marker);
	const places = row ?? inColumns(steps, marker);
	if (!places)
		throw new Error(`The steps on ${where} are too long. Shorten them or move detail to the notes`);
	const solid = (ref: PptxThemeColorRef) => ({
		color: designColor(design, ref),
		themeColorRef: ref,
	});
	const run = (
		text: string,
		points: number,
		ref: PptxThemeColorRef,
		bold = false,
	): TextSegmentInput => ({
		text,
		style: { fontSize: points * PX_PER_PT, bold, ...solid(ref) },
	});
	const accent = ink('accent1');
	const ids: string[] = [];
	for (const [i, { marker: frame }] of places.entries()) {
		builder.addShape('ellipse', {
			...frame,
			fill: { type: 'solid', ...solid(accent) },
			stroke: { color: 'transparent' },
			...(!dated && {
				text: [run(String(i + 1), 20, ink('bg1'), true)],
				textStyle: { alignment: 'center', verticalAlignment: 'middle' },
				insets: { left: 0, top: 0, right: 0, bottom: 0 },
			}),
		});
		ids.push(nameLast(builder, `Step ${i + 1} marker`));
		const step = steps[i]!;
		const { text, sizes } = places[i]!;
		const lines: TextSegmentInput[][] = [
			...(step.when ? [[run(step.when, 16, accent, true)]] : []),
			[run(step.title, sizes[0], ink('tx1'), true)],
			...(step.detail ? [[run(step.detail, sizes[1], design.muted)]] : []),
		];
		builder.addText(
			lines.flatMap((line, l) => [...(l ? [{ text: '\n' }] : []), ...line]),
			{
				...text,
				insets: { left: 0, top: 0, right: 0, bottom: 0 },
				verticalAlignment: 'top',
				wrap: true,
			},
		);
		nameLast(builder, `Step ${i + 1}`);
		spaceParagraphs(builder, lines.length);
	}
	for (let i = 1; i < places.length; i++) {
		const from = places[i - 1]!.marker;
		const to = places[i]!.marker;
		if (!row && from.x !== to.x) continue;
		const half = marker / 2;
		const frame = row
			? { x: from.x + marker, y: from.y + half, width: to.x - from.x - marker, height: 0 }
			: { x: from.x + half, y: from.y + marker, width: 0, height: to.y - from.y - marker };
		// Connection sites of an ellipse run anticlockwise from the top, eight in all.
		builder.addConnector({
			...frame,
			stroke: { width: 2, ...solid(design.quiet) },
			from: { elementId: ids[i - 1]!, site: row ? 6 : 4 },
			to: { elementId: ids[i]!, site: row ? 2 : 0 },
		});
		nameLast(builder, `Link ${i}`);
	}
}

/** Names the shape just added for the Selection pane, and returns its id. */
function nameLast(builder: SlideBuilder, name: string): string {
	const element = builder.getLastElement()!;
	element.name = name;
	return element.id;
}

/** Space between the date, title and detail of a step. */
function spaceParagraphs(builder: SlideBuilder, lines: number): void {
	const element = builder.getLastElement();
	if (element?.type !== 'text' || lines < 2) return;
	for (const segment of (element.textSegments ?? []).slice(1))
		if (segment.text !== '\n')
			segment.paragraphProperties = { paragraphSpacingBefore: 6 * PX_PER_PT };
}
