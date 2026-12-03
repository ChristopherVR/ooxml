import { rotateDelta } from '../../geometry/element-transform';
import { EMU_PER_PIXEL, EMU_PER_POINT, TWIPS_PER_POINT } from '../../units/constants';
import { calcChartPlaceholder } from '../../chart/render/chart-svg-calc-print';
import { primaryFamily } from '../../pdf/write/pdf-drawing-font';
import {
	collectSvgImages,
	drawSvgLayers,
	optimizePdfPicture,
	parseSvgMarkup,
	pdfCssTextWidth,
	pdfDataPictureResource,
	pdfPictureResource,
	staticPdfText,
	type PdfFontSet,
	type PdfImageResource,
	type PdfOptimizeOptions,
	type PdfVectorPage,
} from '../../pdf/write';
import {
	anchorToPixelBox,
	chartView,
	controlListItems,
	controlStateIn,
	createGridMetrics,
	createRefEvaluator,
	formControlSvg,
	renderChartSvg,
	shapeSvg,
	workbookFontFamily,
	type CalcEngine,
	type DrawingAnchor,
	type DrawingObject,
	type GridMetrics,
	type PixelBox,
	type Workbook,
	type Worksheet,
} from '..';
import { isFormControl } from '../read/form-control';
import { calcFormControlSvg } from '../layout/form-control-view';
import { smartArtSvg } from './paint-smart-art';

export interface WorksheetDrawing {
	/** Placement of the drawn graphic before its own transform. */
	box: PixelBox;
	bounds: PixelBox;
	paint: (page: PdfVectorPage, x: number, y: number, warn: (reason: string) => void) => void;
}

function rotatedBounds(box: PixelBox, rotation: number | undefined): PixelBox {
	if (!rotation) return box;
	const { x: cos, y: sin } = rotateDelta(1, 0, rotation);
	const w = Math.abs(cos) * box.w + Math.abs(sin) * box.h;
	const h = Math.abs(sin) * box.w + Math.abs(cos) * box.h;
	return { x: box.x + (box.w - w) / 2, y: box.y + (box.h - h) / 2, w, h };
}

function shapePlacement(anchor: PixelBox, rotation: number | undefined): PixelBox {
	if (!rotation) return anchor;
	const angle = ((rotation % 180) + 180) % 180;
	if (angle < 45 || angle >= 135) return anchor;
	// Excel writes anchor extents in quarter-turned axes in this angle range.
	const { x, y, w, h } = anchor;
	return { x: x + (w - h) / 2, y: y + (h - w) / 2, w: h, h: w };
}

function drawingIsHidden(drawing: DrawingObject) {
	return (
		('hidden' in drawing && drawing.hidden) ||
		(drawing.kind === 'unsupported' && drawing.shape?.hidden)
	);
}

function calcControlAnchor(
	anchor: DrawingAnchor,
	metrics: GridMetrics,
	displayScale: number,
): DrawingAnchor {
	const clamp = (marker: DrawingAnchor['from']) => {
		// Calc keeps each marker at least one twip inside the far edge of its cell.
		const twip = EMU_PER_POINT / TWIPS_PER_POINT;
		const maxColOffset = Math.max(0, metrics.colWidth(marker.col) * EMU_PER_PIXEL - twip);
		const maxRowOffset = Math.max(0, metrics.rowHeight(marker.row) * EMU_PER_PIXEL - twip);
		return {
			...marker,
			colOffset: Math.min(marker.colOffset * displayScale, maxColOffset),
			rowOffset: Math.min(marker.rowOffset * displayScale, maxRowOffset),
		};
	};
	return { from: clamp(anchor.from), ...(anchor.to && { to: clamp(anchor.to) }) };
}

/** Calc counts hidden drawings in the print bounds even though it suppresses the artwork. */
export function hiddenDrawingBounds(sheet: Worksheet, metrics: GridMetrics): PixelBox[] {
	const bounds: PixelBox[] = [];
	for (const drawing of sheet.drawings) {
		if (!drawingIsHidden(drawing)) continue;
		const shape = drawing.kind === 'unsupported' ? drawing.shape : undefined;
		const box = anchorToPixelBox(sheet, drawing.anchor, metrics);
		if (Number.isFinite(box.x + box.y + box.w + box.h) && box.w > 0 && box.h > 0)
			bounds.push(rotatedBounds(shapePlacement(box, shape?.rotation), shape?.rotation));
	}
	return bounds;
}

export async function prepareDrawings(
	workbook: Workbook,
	sheetIndex: number,
	metrics: GridMetrics,
	calc: CalcEngine,
	fonts: PdfFontSet,
	omit: (kind: string, reason: string) => void,
	optimize: PdfOptimizeOptions = {},
	onDownsampled?: () => void,
	calcDisplayScale?: number,
): Promise<WorksheetDrawing[]> {
	const calcPrint = calcDisplayScale !== undefined;
	const sheet = workbook.sheets[sheetIndex]!;
	const refs = createRefEvaluator(workbook, calc, { sheet: sheetIndex });
	const results: WorksheetDrawing[] = [];
	const controls = sheet.drawings.filter(isFormControl);
	const printFont = (family: string) =>
		fonts.prefers(primaryFamily(family)) ? primaryFamily(family) : family;
	const textAscent = (family: string, bold: boolean, italic: boolean) => {
		const name = printFont(family);
		const face = fonts.has(name) ? fonts.pick(name, bold, italic, '')?.font : undefined;
		return face ? face.ascent / face.unitsPerEm : undefined;
	};
	for (const drawing of sheet.drawings) {
		if (drawingIsHidden(drawing)) continue;
		if (drawing.kind === 'formControl' && drawing.printObject === false) continue;
		const shape = drawing.kind === 'unsupported' ? drawing.shape : undefined;
		const anchor =
			calcPrint && drawing.kind === 'formControl' && drawing.legacyAnchor
				? calcControlAnchor(drawing.legacyAnchor, metrics, calcDisplayScale)
				: drawing.anchor;
		const box = shapePlacement(anchorToPixelBox(sheet, anchor, metrics), shape?.rotation);
		if (!(box.w > 0 && box.h > 0) || !Number.isFinite(box.x + box.y + box.w + box.h)) continue;
		if (drawing.kind === 'image') {
			const bytes = workbook.source?.parts.get(drawing.partName);
			let image = bytes && pdfPictureResource(bytes);
			if (!image) {
				omit('picture', 'A worksheet picture could not be decoded.');
				continue;
			}
			if (optimize.optimizeFor === 'minimumSize') {
				const optimized = await optimizePdfPicture(image, box.w, box.h, optimize);
				image = optimized.resource;
				if (optimized.downsampled) onDownsampled?.();
			}
			results.push({
				box,
				bounds: box,
				paint(page, x, y, warn) {
					const crop = drawing.crop;
					const left = crop?.cropLeft ?? 0;
					const top = crop?.cropTop ?? 0;
					const width = box.w / Math.max(0.01, 1 - left - (crop?.cropRight ?? 0));
					const height = box.h / Math.max(0.01, 1 - top - (crop?.cropBottom ?? 0));
					if (
						drawing.effects?.length ||
						drawing.shadow ||
						drawing.line ||
						drawing.rotation ||
						drawing.flipH ||
						drawing.flipV
					)
						warn('Some worksheet picture effects or transforms were left out.');
					page.save();
					page.rect(x, y, box.w, box.h);
					page.op('W n');
					page.concat([width, 0, 0, -height, x - left * width, y - top * height + height]);
					page.drawImage(image);
					page.restore();
				},
			});
			continue;
		}
		const chart =
			drawing.kind === 'chart'
				? drawing
				: drawing.kind === 'unsupported'
					? drawing.chartEx
					: undefined;
		if (chart || shape || drawing.kind === 'smartArt' || drawing.kind === 'formControl') {
			const view = chart && chartView(workbook, sheetIndex, chart, refs, calcPrint);
			let markup: string | undefined;
			let drawingNotes: string[] = [];
			let controlDrawing: ReturnType<typeof calcFormControlSvg>;
			if (view?.supported) {
				if (calcPrint && calcChartPlaceholder(view.type))
					omit(
						'chart',
						`The Calc print profile displays a placeholder for the ${view.type} series.`,
					);
				markup = renderChartSvg(view, box.w, box.h, {
					...(calcPrint
						? {
								calcPrint,
								defaultFontFamily: workbookFontFamily(workbook.theme?.minorFont),
								measureText: pdfCssTextWidth(fonts),
								measureLegendText: pdfCssTextWidth(fonts, printFont),
							}
						: {}),
				});
			} else if (shape)
				markup = shapeSvg(shape, box.w, box.h, {
					theme: workbook.theme,
					...(calcPrint && { calcPrint, textAscent }),
				});
			else if (drawing.kind === 'smartArt') {
				const anchor = anchorToPixelBox(
					sheet,
					drawing.anchor,
					createGridMetrics(sheet, { zoom: 100 }),
				);
				({ markup, notes: drawingNotes } = smartArtSvg(
					drawing,
					box,
					anchor,
					workbook.theme,
					calcPrint ? textAscent : undefined,
					calcPrint,
				));
			} else if (drawing.kind === 'formControl') {
				const { state } = controlStateIn(workbook, sheetIndex, controls, drawing);
				const items = controlListItems(workbook, sheetIndex, drawing);
				if (calcPrint)
					controlDrawing = calcFormControlSvg(drawing, state, box, calcDisplayScale, items);
				markup = controlDrawing?.markup ?? formControlSvg(drawing, state, box.w, box.h, { items });
			}
			const svg = markup && (await parseSvgMarkup(markup));
			const kind = chart ? 'chart' : shape ? 'shape' : drawing.kind;
			if (!svg) {
				omit(kind, 'The worksheet drawing could not be rendered.');
				continue;
			}
			const images = new Map<string, PdfImageResource>();
			for (const href of collectSvgImages(svg)) {
				const image = pdfDataPictureResource(href);
				if (image) images.set(href, image);
			}
			results.push({
				box,
				bounds: rotatedBounds(box, shape?.rotation),
				paint(page, x, y, warn) {
					page.save();
					page.concat([1, 0, 0, 1, x, y]);
					const result = drawSvgLayers(
						page,
						svg,
						images,
						fonts,
						1,
						calcPrint && (chart || shape || drawing.kind === 'smartArt') ? printFont : undefined,
					);
					if (controlDrawing?.captions.length) {
						page.fillColor(0, 0, 0);
						for (const caption of controlDrawing.captions) {
							const text = staticPdfText(
								caption.text,
								{
									family: printFont(caption.family),
									size: caption.size,
									glyphPositionUnit: controlDrawing.glyphPositionUnit,
									roundGlyphPositions: true,
								},
								fonts,
							);
							if (text.missingGlyphs) warn('Some form control characters have no available font.');
							text.paint(page, caption.x, caption.y);
						}
					}
					page.restore();
					for (const reason of result.omitted) omit(kind, reason);
					for (const note of drawingNotes) warn(note);
					for (const note of result.notes) warn(note);
				},
			});
			continue;
		}
		omit(drawing.kind, 'The worksheet drawing type is unsupported in PDF export.');
	}
	return results;
}
