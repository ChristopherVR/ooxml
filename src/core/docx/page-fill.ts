/**
 * Non-solid page backgrounds (Design > Page Color > Fill Effects). Word writes them as
 * `w:background/v:background/v:fill` beside the `w:color` fallback: a gradient, a texture (a
 * tiled picture), a picture (stretched over the page) or a pattern. The fill is read for painting
 * only; the source XML is kept as it is until the page colour changes, which replaces
 * `w:background` (`applyPageBackground`).
 */
import { readVmlGradient, vmlRgb } from '../drawingml/vml-fill';
import { buildChartGradientDef, type ChartGradientFill } from '../drawingml/gradient-definition';
import { chartGradientMarkup } from '../drawingml/gradient-markup';
import { finiteNumberText } from '../units/finite';
import { imageContentType as guessContentType } from '../drawingml/image-content-type';
import {
	contentTypeForPart,
	resolveInternalTarget,
	type ContentTypes,
	type Relationship,
} from './package-parts';
import { parsePageBackground } from './page-background';
import { readPagePattern, type PagePattern } from './page-pattern';
import { vmlImageId, VML_NS } from './vml-placement';
import { first, isElement, type XmlElement } from './xml';

/** A page fill that can be painted. */
export type PageFill =
	| PagePattern
	| { kind: 'gradient'; gradient: ChartGradientFill }
	| {
			kind: 'picture';
			partName: string;
			contentType: string;
			/** Texture (`type="tile"`): repeated at the picture's own size; else stretched. */
			tile: boolean;
	  };

interface PageFillContext {
	rels: ReadonlyMap<string, Relationship>;
	contentTypes: ContentTypes;
	mediaParts: ReadonlySet<string>;
	/** The bytes of the pattern bitmap (`pagePatternPartName`), read by the caller. */
	patternBytes?: Uint8Array | undefined;
}

function vmlChild(parent: XmlElement | undefined, local: string): XmlElement | undefined {
	for (const child of Array.from(parent?.childNodes ?? []))
		if (isElement(child) && child.namespaceURI === VML_NS && child.localName === local)
			return child;
	return undefined;
}

/** VML fill attributes are read by local name: Word writes `o:opacity2` beside `opacity`. */
function attributes(element: XmlElement): (name: string) => string | undefined {
	return (name) => {
		for (const attribute of Array.from(element.attributes))
			if (attribute.localName === name) return attribute.value;
		return undefined;
	};
}

/** The background's VML fill and the reader of its attributes, when the page is filled. */
function backgroundFill(root: XmlElement | null | undefined) {
	const background = vmlChild(first(root, 'background'), 'background');
	const fill = vmlChild(background, 'fill');
	if (!background || !fill || background.getAttribute('filled')?.toLowerCase() === 'f') return;
	const attr = attributes(fill);
	return { background, fill, attr, type: attr('type')?.trim().toLowerCase() };
}

/** The package part of the fill's picture, when it is in the package. */
function fillPart(fill: XmlElement, context: PageFillContext): string | undefined {
	const rel = context.rels.get(vmlImageId(fill) ?? '');
	if (!rel || rel.mode === 'External') return;
	const partName = resolveInternalTarget(rel.target);
	return context.mediaParts.has(partName) ? partName : undefined;
}

/** The part holding the bitmap of a pattern page fill, for the caller to read its bytes. */
export function pagePatternPartName(
	root: XmlElement | null | undefined,
	context: PageFillContext,
): string | undefined {
	const read = backgroundFill(root);
	return read?.type === 'pattern' ? fillPart(read.fill, context) : undefined;
}

/**
 * The painted fill of `w:document/w:background`: a gradient, texture, picture or pattern. A
 * pattern needs `context.patternBytes`; without them, or when they cannot be read, the page
 * shows its colour.
 */
export function parsePageFill(
	root: XmlElement | null | undefined,
	context: PageFillContext,
): PageFill | undefined {
	const read = backgroundFill(root);
	if (!read) return;
	const { background, fill, attr, type } = read;
	if (type === 'gradient' || type === 'gradientradial') {
		const gradient = readVmlGradient(attr, background.getAttribute('fillcolor') ?? undefined);
		return gradient && { kind: 'gradient', gradient };
	}
	if (type === 'pattern') {
		if (!context.patternBytes || !fillPart(fill, context)) return;
		// The foreground is the background's fill colour, then the page colour Word writes beside it.
		const pageColor = parsePageBackground(root);
		const foreground =
			vmlRgb(background.getAttribute('fillcolor') ?? undefined) ??
			(pageColor ? `#${pageColor}` : '#FFFFFF');
		const back = vmlRgb(attr('color2')) ?? '#FFFFFF';
		return readPagePattern(context.patternBytes, foreground.toUpperCase(), back.toUpperCase());
	}
	if (type !== 'tile' && type !== 'frame') return;
	const partName = fillPart(fill, context);
	if (!partName) return;
	return {
		kind: 'picture',
		partName,
		contentType: contentTypeForPart(context.contentTypes, partName) ?? guessContentType(partName),
		tile: type === 'tile',
	};
}

/**
 * A standalone SVG of a gradient page fill, `width` x `height` user units (CSS pixels for the
 * view, the page box for the PDF). Nonfinite or negative dimensions produce zero-sized sides. `circular` draws a rectangular radial gradient as a circular
 * one, for painters that cannot draw the banded rectangle picture.
 */
export function pageGradientSvg(
	gradient: ChartGradientFill,
	width: number,
	height: number,
	circular = false,
): string {
	// Converted, not passed through: the sides are written into the markup below.
	const pageWidth = Math.max(0, Number(finiteNumberText(width)));
	const pageHeight = Math.max(0, Number(finiteNumberText(height)));
	const { path, ...unbanded } = gradient;
	const fill = circular && path === 'rect' ? unbanded : gradient;
	const def = buildChartGradientDef('dve-page-fill', fill, {
		width: pageWidth,
		height: pageHeight,
		shape: 'rect',
	});
	return (
		`<svg xmlns="http://www.w3.org/2000/svg" width="${pageWidth}" height="${pageHeight}" ` +
		`viewBox="0 0 ${pageWidth} ${pageHeight}" preserveAspectRatio="none"><defs>${chartGradientMarkup(def)}</defs>` +
		`<rect width="${pageWidth}" height="${pageHeight}" fill="url(#dve-page-fill)"/></svg>`
	);
}
