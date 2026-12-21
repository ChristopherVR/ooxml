/**
 * The Draw Borders pen of Table Design (Pen Style, Pen Weight and Pen Color): what Borders draws
 * with. A viewer keeps one pen for its life, as PowerPoint keeps one per window, and passes it to
 * the galleries as `RibbonGalleryContext.tablePen`.
 *
 * @module render/ribbon-galleries/table-border-pen
 */
import type {
	RibbonGalleryContext,
	TableBorderPen,
	TableBorderPenDash,
	TableBorderPenStore,
	TableDrawTool,
} from './gallery-types';

/** PowerPoint's starting pen: a solid 1 pt black line. */
export const DEFAULT_TABLE_BORDER_PEN: TableBorderPen = Object.freeze({
	dash: 'solid',
	weight: 1,
	color: '#000000',
});

/** Pen Style's entries, in PowerPoint's order, with their English names. */
export const TABLE_PEN_DASHES: ReadonlyArray<{ dash: TableBorderPenDash; label: string }> = [
	{ dash: 'solid', label: 'Solid' },
	{ dash: 'sysDot', label: 'Round Dot' },
	{ dash: 'sysDash', label: 'Square Dot' },
	{ dash: 'dash', label: 'Dash' },
	{ dash: 'dashDot', label: 'Dash Dot' },
	{ dash: 'lgDash', label: 'Long Dash' },
	{ dash: 'lgDashDot', label: 'Long Dash Dot' },
	{ dash: 'lgDashDotDot', label: 'Long Dash Dot Dot' },
];

/** Pen Weight's entries in points, as PowerPoint lists them. */
export const TABLE_PEN_WEIGHTS: readonly number[] = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

const HEX = /^#[0-9a-f]{6}$/iu;

/** A copy of `pen` with an unknown dash, weight or colour replaced by the default's. */
function normalisePen(pen: TableBorderPen): TableBorderPen {
	const dash = TABLE_PEN_DASHES.some((entry) => entry.dash === pen.dash)
		? pen.dash
		: DEFAULT_TABLE_BORDER_PEN.dash;
	const weight =
		Number.isFinite(pen.weight) && pen.weight > 0 && pen.weight <= 1584
			? pen.weight
			: DEFAULT_TABLE_BORDER_PEN.weight;
	const color = HEX.test(pen.color) ? pen.color.toLowerCase() : DEFAULT_TABLE_BORDER_PEN.color;
	return { dash, weight, color, ...(pen.colorRef && { colorRef: { ...pen.colorRef } }) };
}

/** A viewer's pen, starting at `initial` (PowerPoint's solid 1 pt black line by default). */
export function createTableBorderPen(
	initial: TableBorderPen = DEFAULT_TABLE_BORDER_PEN,
): TableBorderPenStore {
	let pen = normalisePen(initial);
	let tool: TableDrawTool | null = null;
	const listeners = new Set<() => void>();
	const notify = () => {
		for (const listener of [...listeners]) listener();
	};
	return {
		get: () => pen,
		set(next) {
			pen = normalisePen(next);
			notify();
		},
		tool: () => tool,
		setTool(next) {
			if (next === tool) return;
			tool = next;
			notify();
		},
		subscribe(listener) {
			listeners.add(listener);
			return () => {
				listeners.delete(listener);
			};
		},
	};
}

/** The pen the galleries draw with: the viewer's, or the default when it passes none. */
export function tablePenOf(ctx: RibbonGalleryContext): TableBorderPen {
	return ctx.tablePen?.get() ?? DEFAULT_TABLE_BORDER_PEN;
}

/** "1 1/2" as PowerPoint writes it: whole points and a vulgar fraction ("1½"). */
export function penWeightText(weight: number): string {
	const whole = Math.floor(weight);
	const fraction = { 0.25: '¼', 0.5: '½', 0.75: '¾' }[weight - whole] ?? '';
	if (!fraction) return String(weight);
	return whole === 0 ? fraction : `${whole}${fraction}`;
}

/** CSS px for a pen weight in points. */
export function penWidthPx(weight: number): number {
	return (weight * 96) / 72;
}

/** `stroke-dasharray` for a pen dash, in units of the line width (the tiles' previews). */
export function penDashArray(dash: TableBorderPenDash): string | undefined {
	return {
		solid: undefined,
		sysDot: '0.01 2',
		sysDash: '1 1',
		dash: '4 3',
		dashDot: '4 3 1 3',
		lgDash: '8 3',
		lgDashDot: '8 3 1 3',
		lgDashDotDot: '8 3 1 3 1 3',
	}[dash];
}
