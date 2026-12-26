/**
 * The text of a page SVG as an invisible layer (render mode 3) over a picture of that page, so a
 * page the PDF cannot draw as vectors still has selectable, searchable text. The layer uses the
 * glyphless `PdfTextLayerFont`, so it needs no font for the characters and conforms to PDF/A.
 */
import { composeAffine, IDENTITY_AFFINE, type AffineMatrix } from '../../geometry/affine';
import { childElements } from './pdf-svg-dom';
import { drawSvgText, type SvgFontFamilyMapper } from './pdf-svg-text';
import { parseTransform, PdfFallback } from './pdf-svg-style';
import { viewBoxMatrix } from './pdf-svg-viewbox';
import type { PdfFontSet } from './pdf-embedded-font';
import type { PdfTextLayerFont } from './pdf-text-layer-font';
import type { PdfVectorPage } from './pdf-vector';

/** How `drawSvgText` writes a layer: its font, and the characters in the order they are drawn. */
export interface SvgTextLayer {
	readonly font: PdfTextLayerFont;
	readonly visualText: (source: string) => string;
}

/** Past this many elements the rest of the page keeps its picture only. */
const MAX_NODES = 250_000;

function childMatrix(element: Element, matrix: AffineMatrix): AffineMatrix | undefined {
	const own = parseTransform(element.getAttribute('transform')).reduce(composeAffine, matrix);
	if (element.localName !== 'svg') return own;
	const [x, y, width, height] = ['x', 'y', 'width', 'height'].map((name) =>
		Number(element.getAttribute(name) ?? (name.length > 1 ? NaN : 0)),
	) as [number, number, number, number];
	if (![x, y, width, height].every(Number.isFinite)) return own;
	const view = viewBoxMatrix(element, width, height);
	if (!(width > 0 && height > 0) || !view.every(Number.isFinite)) return undefined;
	return composeAffine(composeAffine(own, [1, 0, 0, 1, x, y]), view);
}

/** Writes the text of `svg` (user units of one inch, y down, as `convertSvgPage` takes it). */
export async function drawSvgTextLayer(
	page: PdfVectorPage,
	svg: Element,
	fonts: PdfFontSet,
	familyOf?: SvgFontFamilyMapper,
): Promise<void> {
	const { visualText } = await import('./pdf-visual-text');
	const layer: SvgTextLayer = { font: fonts.textLayer, visualText };
	const pending: { element: Element; matrix: AffineMatrix }[] = [];
	const queue = (parent: Element, matrix: AffineMatrix) => {
		for (const element of childElements(parent).reverse()) pending.push({ element, matrix });
	};
	// Every text sets its own transform, so the graphics states do not nest as deep as the drawing.
	queue(svg, composeAffine([72, 0, 0, -72, 0, page.height], IDENTITY_AFFINE));
	for (let count = 0; pending.length && count < MAX_NODES; count++) {
		const { element, matrix } = pending.pop()!;
		if (element.getAttribute('display') === 'none') continue;
		// Hidden from assistive tools: the copies an effect draws, whose text would be selected twice.
		if (element.getAttribute('aria-hidden') === 'true') continue;
		if (!['g', 'svg', 'text'].includes(element.localName)) continue;
		const placed = childMatrix(element, matrix);
		if (!placed) continue;
		if (element.localName !== 'text') {
			queue(element, placed);
			continue;
		}
		try {
			page.paint(() => {
				page.save();
				page.concat(placed);
				drawSvgText(page, element, 1, fonts, familyOf, layer);
				page.restore();
			});
		} catch (error) {
			// The picture still shows a text the layer cannot hold.
			if (!(error instanceof PdfFallback)) throw error;
		}
	}
}
