// SmartArt in Print Layout and the PDF export: the diagram's drawing as a Word drawing group
// (`diagram-paint.ts`), painted like any group with its labels laid out as text boxes, or the
// diagram's labelled frame while there is nothing to draw yet.
import { docxDiagramShape } from '../diagram-paint';
import type { InlineImage } from '../inline-model';
import type { ThemeCatalog } from '../theme-model';
import type { LayoutObject } from './input';
import type { TextMeasurer } from './measure';
import { shapePaint } from './shape-paint';
import type { TextBoxLayouts } from './text-box-layout';

/** The paint of a SmartArt drawing; nothing for any other drawing. */
export function smartArtPaint(
	image: Pick<InlineImage, 'diagram' | 'shape' | 'widthPx' | 'heightPx' | 'altText'>,
	theme?: ThemeCatalog,
	textBoxes?: TextBoxLayouts,
	shortDateFormat?: string,
	measurer?: TextMeasurer,
): Pick<LayoutObject, 'chart' | 'groupTextBoxes'> {
	const diagram = image.diagram;
	if (!diagram || image.shape) return {};
	const label = image.altText || diagram.name || 'SmartArt';
	const shape = docxDiagramShape(diagram, theme);
	const paint = shape
		? shapePaint(
				{ shape, widthPx: image.widthPx, heightPx: image.heightPx },
				theme,
				textBoxes,
				`smartart${diagram.id ?? ''}`,
				shortDateFormat,
				measurer,
			)
		: {};
	if (!paint.chart?.svg) return { chart: { label: 'SmartArt' } };
	return {
		chart: { ...paint.chart, label },
		...(paint.groupTextBoxes ? { groupTextBoxes: paint.groupTextBoxes } : {}),
	};
}
