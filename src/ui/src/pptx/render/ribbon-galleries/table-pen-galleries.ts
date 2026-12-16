/**
 * Table Design > Draw Borders: Pen Style, Pen Weight and Pen Color set the viewer's pen
 * (`table-border-pen.ts`), which Borders draws with. A pick changes no slide, so it returns no
 * result; the descriptors are live, so an open ribbon marks the new pen at once.
 *
 * PowerPoint's Draw Table and Eraser (drawing and erasing lines on the slide with the pen) are
 * not offered.
 *
 * @module render/ribbon-galleries/table-pen-galleries
 */
import {
	colourGalleryFooter,
	colourGallerySections,
	resolveColourGalleryPick,
} from './gallery-colour-sections';
import type { RibbonGalleryModule } from './gallery-module';
import type {
	RibbonGalleryContext,
	RibbonGalleryDescriptor,
	RibbonGalleryId,
	TableBorderPen,
	TableBorderPenDash,
} from './gallery-types';
import {
	TABLE_PEN_DASHES,
	TABLE_PEN_WEIGHTS,
	penDashArray,
	penWeightText,
	tablePenOf,
} from './table-border-pen';

const LINE_WIDTH = 72;
const LINE_HEIGHT = 12;

/** A line drawn with a catalogue dash and a catalogue weight; never built from document text. */
function lineTile(dash: TableBorderPenDash, weight: number): string {
	const stroke = Math.min(Math.max(weight * 1.6, 1), 10).toFixed(2);
	const unit = Number(stroke);
	const pattern = penDashArray(dash);
	const dashes = pattern
		? ` stroke-dasharray="${pattern
				.split(' ')
				.map((part) => (Number(part) * unit).toFixed(2))
				.join(' ')}"`
		: '';
	const cap = dash === 'sysDot' ? 'round' : 'butt';
	return `<svg xmlns="http://www.w3.org/2000/svg" width="${LINE_WIDTH}" height="${LINE_HEIGHT}" viewBox="0 0 ${LINE_WIDTH} ${LINE_HEIGHT}" role="img" aria-hidden="true"><line x1="2" y1="6" x2="70" y2="6" stroke="currentColor" stroke-width="${stroke}" stroke-linecap="${cap}"${dashes}/></svg>`;
}

/** Store `pen` (when the viewer has a pen) and change nothing on the slide. */
function setPen(ctx: RibbonGalleryContext, pen: TableBorderPen): null {
	ctx.tablePen?.set(pen);
	return null;
}

/** A pen gallery: disabled without a table, and live on the viewer's pen. */
function penGallery(
	build: (
		ctx: RibbonGalleryContext,
		pen: TableBorderPen,
	) => Omit<RibbonGalleryDescriptor, 'disabled'>,
	apply: RibbonGalleryModule['apply'],
): RibbonGalleryModule {
	const module: RibbonGalleryModule = {
		build(ctx) {
			const store = ctx.tablePen;
			return {
				...build(ctx, tablePenOf(ctx)),
				disabled: ctx.element?.type !== 'table',
				...(store && {
					live: {
						subscribe: (listener) => store.subscribe(listener),
						rebuild: () => module.build(ctx),
					},
				}),
			};
		},
		apply,
	};
	return module;
}

function header(id: RibbonGalleryId, key: string, label: string) {
	return { id, labelKey: `pptx.gallery.tableDesign.${key}`, label };
}

export const TABLE_PEN_STYLE_GALLERY = penGallery(
	(_ctx, pen) => ({
		...header('tablePenStyle', 'penStyle', 'Pen Style'),
		sections: [
			{
				id: 'dashes',
				list: true,
				columns: 1,
				tileWidth: LINE_WIDTH,
				tileHeight: LINE_HEIGHT,
				items: TABLE_PEN_DASHES.map(({ dash, label }) => ({
					id: dash,
					labelKey: `pptx.gallery.tableDesign.dash.${dash}`,
					label,
					previewSvg: lineTile(dash, 1),
					applied: pen.dash === dash,
				})),
			},
		],
	}),
	(itemId, ctx) => {
		const entry = TABLE_PEN_DASHES.find((candidate) => candidate.dash === itemId);
		return entry ? setPen(ctx, { ...tablePenOf(ctx), dash: entry.dash }) : null;
	},
);

export const TABLE_PEN_WEIGHT_GALLERY = penGallery(
	(_ctx, pen) => ({
		...header('tablePenWeight', 'penWeight', 'Pen Weight'),
		sections: [
			{
				id: 'weights',
				list: true,
				columns: 1,
				tileWidth: LINE_WIDTH,
				tileHeight: LINE_HEIGHT,
				items: TABLE_PEN_WEIGHTS.map((weight) => ({
					id: String(weight),
					labelKey: 'pptx.gallery.tableDesign.penWeight.value',
					labelParams: { weight: penWeightText(weight) },
					label: `${penWeightText(weight)} pt`,
					previewSvg: lineTile('solid', weight),
					applied: pen.weight === weight,
				})),
			},
		],
	}),
	(itemId, ctx) => {
		const weight = TABLE_PEN_WEIGHTS.find((candidate) => String(candidate) === itemId);
		return weight === undefined ? null : setPen(ctx, { ...tablePenOf(ctx), weight });
	},
);

export const TABLE_PEN_COLOR_GALLERY = penGallery(
	(ctx, pen) => ({
		...header('tablePenColor', 'penColor', 'Pen Color'),
		sections: colourGallerySections(ctx, { hex: pen.color, ref: pen.colorRef }),
		footer: colourGalleryFooter(
			'pptx.gallery.tableDesign.pen.moreColors',
			'More Colors...',
			pen.color,
		),
	}),
	(itemId, ctx, action) => {
		const pick = resolveColourGalleryPick(itemId, ctx, action);
		if (!pick) return null;
		const { colorRef: _previous, ...pen } = tablePenOf(ctx);
		return setPen(ctx, { ...pen, color: pick.hex, ...(pick.ref && { colorRef: pick.ref }) });
	},
);
