/**
 * Non-solid page backgrounds (Design > Page Color > Fill Effects). Word writes them as
 * `w:background/v:background/v:fill` beside the `w:color` fallback: a gradient, a texture (a
 * tiled picture), a picture (stretched over the page) or a pattern. The fill is read for painting
 * only; the source XML is kept as it is until the page colour changes, which replaces
 * `w:background` (`applyPageBackground`).
 */
import { readVmlGradient } from '../drawingml/vml-fill';
import { buildChartGradientDef, type ChartGradientFill } from '../drawingml/gradient-definition';
import { chartGradientMarkup } from '../drawingml/gradient-markup';
import { imageContentType as guessContentType } from '../drawingml/image-content-type';
import {
	contentTypeForPart,
	resolveInternalTarget,
	type ContentTypes,
	type Relationship,
} from './package-parts';
import { vmlImageId, VML_NS } from './vml-placement';
import { first, isElement, type XmlElement } from './xml';

/** A page fill that can be painted. Patterns are not: they show the page colour instead. */
export type PageFill =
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

/** The painted fill of `w:document/w:background`, if it has a gradient, texture or picture. */
export function parsePageFill(
	root: XmlElement | null | undefined,
	context: PageFillContext,
): PageFill | undefined {
	const background = vmlChild(first(root, 'background'), 'background');
	const fill = vmlChild(background, 'fill');
	if (!background || !fill || background.getAttribute('filled')?.toLowerCase() === 'f') return;
	const attr = attributes(fill);
	const type = attr('type')?.trim().toLowerCase();
	if (type === 'gradient' || type === 'gradientradial') {
		const gradient = readVmlGradient(attr, background.getAttribute('fillcolor') ?? undefined);
		return gradient && { kind: 'gradient', gradient };
	}
	if (type !== 'tile' && type !== 'frame') return;
	const rel = context.rels.get(vmlImageId(fill) ?? '');
	if (!rel || rel.mode === 'External') return;
	const partName = resolveInternalTarget(rel.target);
	if (!context.mediaParts.has(partName)) return;
	return {
		kind: 'picture',
		partName,
		contentType: contentTypeForPart(context.contentTypes, partName) ?? guessContentType(partName),
		tile: type === 'tile',
	};
}

/**
 * A standalone SVG of a gradient page fill, `width` x `height` user units (CSS pixels for the
 * view, the page box for the PDF). `circular` draws a rectangular radial gradient as a circular
 * one, for painters that cannot draw the banded rectangle picture.
 */
export function pageGradientSvg(
	gradient: ChartGradientFill,
	width: number,
	height: number,
	circular = false,
): string {
	const { path, ...unbanded } = gradient;
	const fill = circular && path === 'rect' ? unbanded : gradient;
	const def = buildChartGradientDef('dve-page-fill', fill, { width, height, shape: 'rect' });
	return (
		`<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" ` +
		`viewBox="0 0 ${width} ${height}" preserveAspectRatio="none"><defs>${chartGradientMarkup(def)}</defs>` +
		`<rect width="${width}" height="${height}" fill="url(#dve-page-fill)"/></svg>`
	);
}
