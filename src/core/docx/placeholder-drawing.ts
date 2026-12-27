// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// Which drawings the views show only as a labelled placeholder. A non-picture drawing carries the
// kind it was read as (`InlineImage.unsupported`), but most of them are drawn: charts through the
// shared chart painter, SmartArt from its drawing or the approximate layout of its nodes, shapes,
// text boxes and VML artwork through the shape painter, ink on the Draw tab. Only what none of
// those can draw is named by the load notice (`parse-warnings.ts`).
import type { DocxChart } from './chart-model';
import type { InlineImage } from './inline-model';

/** Whether the chart painter has something to draw: a classic chart group or an extended chart. */
function chartDrawn(chart: DocxChart): boolean {
	return Boolean(chart.chartEx || chart.chartSpace?.plotArea.groups.length);
}

/** The kind a drawing's placeholder names, or undefined when the drawing is drawn. */
export function placeholderDrawingKind(image: InlineImage): string | undefined {
	if (!image.unsupported) return undefined;
	// Ink, shapes (VML artwork and text box frames included), horizontal lines and watermarks.
	if (image.ink || image.legacyInk || image.shape) return undefined;
	// Its frame, and a warning of its own, say that it is a link.
	if (image.linkedPicture) return undefined;
	if (image.horizontalRule || image.watermark || image.pictureWatermark) return undefined;
	if (image.chart) return chartDrawn(image.chart) ? undefined : image.unsupported;
	if (image.diagram)
		return image.diagram.drawing?.shapes.length || image.diagram.nodes.length
			? undefined
			: image.unsupported;
	return image.unsupported;
}

/** Whether `image` is drawn from its model and not from a part: a shape, a chart, a linked picture. */
export const isModelledDrawing = (image: InlineImage): boolean =>
	Boolean(image.unsupported || image.shape) &&
	!image.partName &&
	!image.ink &&
	!image.watermark &&
	!image.pictureWatermark &&
	!image.signatureLine;
