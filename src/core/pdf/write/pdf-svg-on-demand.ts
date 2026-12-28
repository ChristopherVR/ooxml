/**
 * The parts of the SVG converter that few pages need, loaded with the first page that does: gradient
 * regions (`pdf-svg-regions.ts`), the letters of WordArt (`pdf-svg-letters.ts`) and the invisible text over a picture page
 * (`pdf-svg-text-layer.ts`). The build gives each a file of its own (`tsup.config.ts`).
 */
import type { PdfFontSet } from './pdf-embedded-font';
import { descendantElements } from './pdf-svg-dom';
import { prepareSvgText, type SvgFontFamilyMapper } from './pdf-svg-text';
import type { PdfVectorPage } from './pdf-vector';

/** What paints a fill or outline made of several gradients. */
export type SvgRegions = typeof import('./pdf-svg-regions');

/** What paints the letters of WordArt. */
export type SvgLetters = typeof import('./pdf-svg-letters');

/**
 * What `svg` needs for text with a gradient or an outline (`data-letters`) or along a path;
 * `undefined` when it has none. Without it such text is drawn straight in one colour.
 */
export async function loadSvgLetters(svg: Element): Promise<SvgLetters | undefined> {
	const used = descendantElements(svg).some(
		(node) => node.localName === 'textPath' || node.hasAttribute('data-letters'),
	);
	return used ? import('./pdf-svg-letters') : undefined;
}

/**
 * What `svg` needs for patterns made of gradient regions; `undefined` when it has no pattern that
 * may be one. Without it such a pattern is content the vector path cannot represent.
 */
export async function loadSvgRegions(svg: Element): Promise<SvgRegions | undefined> {
	const used = descendantElements(svg).some(
		(node) =>
			node.localName === 'pattern' &&
			(node.getAttribute('patternContentUnits') === 'objectBoundingBox' ||
				node.hasAttribute('data-regions')),
	);
	return used ? import('./pdf-svg-regions') : undefined;
}

/**
 * Writes the text of `svg` (user units of one inch, y down, as `convertSvgPage` takes it) as an
 * invisible layer, so the text of a picture page can be selected and searched.
 */
export async function drawSvgTextLayer(
	page: PdfVectorPage,
	svg: Element,
	fonts: PdfFontSet,
	familyOf?: SvgFontFamilyMapper,
): Promise<void> {
	await prepareSvgText(svg, fonts, familyOf);
	const { paintSvgTextLayer } = await import('./pdf-svg-text-layer');
	paintSvgTextLayer(page, svg, fonts, familyOf);
}
