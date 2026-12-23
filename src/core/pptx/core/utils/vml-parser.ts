/**
 * VML (Vector Markup Language) shape parser.
 *
 * Converts legacy VML elements (`v:shape`, `v:rect`, `v:oval`, `v:line`,
 * `v:roundrect`, `v:polyline`, `v:arc`, `v:group`) found in older PPTX
 * files into the standard {@link PptxElement} types used by the viewer.
 *
 * VML is defined in ECMA-376 Part 4 and was the primary shape format
 * before DrawingML. Older .pptx files (pre-Office 2010) may contain VML
 * shapes as fallback content or as primary shape definitions.
 *
 * @module vml-parser
 */

import type {
	PptxElement,
	ShapePptxElement,
	GroupPptxElement,
	ShapeStyle,
	XmlObject,
} from '../types';
import { extractVmlFill, extractVmlStroke } from './vml-fill-stroke-parser';
import { vmlCustomGeometry, parseVmlLine, parseVmlPolylinePoints } from './vml-path-converter';
import { vmlShare } from '../../../drawingml/vml-fill';
import { vmlTypes, type VmlTypeLookup } from '../../../drawingml/vml-types';
import { mapVmlShapeType, vmlTagToShapeType } from './vml-shape-type-map';
import {
	parseVmlStyle,
	extractVmlBounds,
	extractVmlRotation,
	extractVmlFlip,
} from './vml-style-parser';
import { extractVmlText } from './vml-text-parser';

// ── Re-exports from sub-modules (backward compatibility) ─────────────

export {
	parseCssDimension,
	parseVmlStyle,
	extractVmlBounds,
	extractVmlRotation,
	extractVmlFlip,
} from './vml-style-parser';
export { parseVmlColor, parseVmlOpacity } from './vml-color-parser';
export { extractVmlFill, extractVmlStroke } from './vml-fill-stroke-parser';
export { convertVmlPathToSvg, parseVmlLine, parseVmlPolylinePoints } from './vml-path-converter';
export { mapVmlShapeType, vmlTagToShapeType } from './vml-shape-type-map';
export { extractVmlText, extractTextFromXmlNode } from './vml-text-parser';

/** VML element tag names we recognise as renderable shapes. */
export const VML_SHAPE_TAGS = new Set([
	'v:shape',
	'v:rect',
	'v:oval',
	'v:line',
	'v:roundrect',
	'v:polyline',
	'v:arc',
	'v:group',
	'v:image',
]);

export function vmlShapeTypes(
	container: Record<string, unknown>,
	parent?: VmlTypeLookup<XmlObject>,
) {
	const defs = container['v:shapetype'];
	const list = (Array.isArray(defs) ? defs : defs ? [defs] : []) as XmlObject[];
	return vmlTypes(list, (node) => String(node?.['@_id'] ?? ''), parent);
}

function inheritPaint(base: XmlObject | undefined, node: XmlObject): XmlObject {
	if (!base) return node;
	const merged: XmlObject = { ...base, ...node };
	for (const part of ['fill', 'stroke']) {
		const tag = `v:${part}`;
		if (!base[tag]) continue;
		const color = node[`@_${part}color`];
		merged[tag] = {
			...(base[tag] as XmlObject),
			...(color != null && { '@_color': color }),
			...(node[tag] as XmlObject | undefined),
		};
	}
	return merged;
}

/**
 * Parse a single VML shape element into a {@link PptxElement}.
 *
 * @param tag - The VML tag name (e.g. "v:shape", "v:rect")
 * @param node - The parsed XML node
 * @param idPrefix - ID prefix for the generated element
 * @param index - Index within this tag type (for unique IDs)
 */
export function parseVmlElement(
	tag: string,
	node: XmlObject,
	idPrefix: string,
	index: number,
	lookup?: VmlTypeLookup<XmlObject>,
	depth = 0,
): PptxElement | null {
	try {
		if (tag === 'v:group') {
			return depth >= 64 ? null : parseVmlGroup(node, idPrefix, index, depth, lookup);
		}

		const base = lookup?.(String(node['@_type'] ?? ''));
		const id = `${idPrefix}vml-${index}`;
		const styleMap = parseVmlStyle(String(node['@_style'] || ''));

		// Position and size
		let bounds: { x: number; y: number; width: number; height: number };
		if (tag === 'v:line') {
			bounds = parseVmlLine(node);
		} else {
			bounds = extractVmlBounds(styleMap);
		}

		// Rotation and flip
		const rotation = extractVmlRotation(styleMap);
		const { flipHorizontal, flipVertical } = extractVmlFlip(styleMap);

		// Shape type
		let shapeType: string;
		if (tag === 'v:shape' || tag === 'v:image') {
			shapeType = mapVmlShapeType(
				String(node['@_o:spt'] || node['@_spt'] || base?.['@_o:spt'] || base?.['@_spt'] || ''),
				String(node['@_type'] || ''),
			);
		} else {
			shapeType = vmlTagToShapeType(tag);
		}

		// For v:roundrect, extract arc size as adjustment
		let shapeAdjustments: Record<string, number> | undefined;
		if (tag === 'v:roundrect') {
			const arcsize = String(node['@_arcsize'] || '').trim();
			if (arcsize.length > 0) {
				// A share of the shorter side, as `roundRect`'s guide is (Word writes its default as 10923f).
				const share = vmlShare(arcsize);
				if (share !== undefined) {
					shapeAdjustments = { adj: Math.round(Math.min(0.5, share) * 100000) };
				}
			}
		}

		const paint = inheritPaint(base, node);
		const shapeStyle: ShapeStyle = { ...extractVmlFill(paint), ...extractVmlStroke(paint) };
		const geometry =
			tag === 'v:shape'
				? vmlCustomGeometry(node, base, bounds, shapeStyle.strokeWidth ?? 0)
				: undefined;
		const polyline =
			tag === 'v:polyline' ? parseVmlPolylinePoints(node, bounds.width, bounds.height) : undefined;
		if (geometry || polyline) shapeType = 'custom';
		if (geometry?.customGeometryPaths.every((p) => p.fillMode === 'none'))
			shapeStyle.fillMode = 'none';
		if (geometry?.customGeometryPaths.every((p) => p.stroke === false)) shapeStyle.strokeWidth = 0;

		// Visibility
		const visibilityHidden = styleMap['visibility'] === 'hidden' || styleMap['display'] === 'none';

		// Text
		const textResult = extractVmlText(node);

		const element: ShapePptxElement = {
			type: 'shape',
			id,
			x: bounds.x,
			y: bounds.y,
			width: bounds.width || 100,
			height: bounds.height || 100,
			shapeType,
			shapeStyle,
			shapeAdjustments,
			...geometry,
			...(polyline && { pathData: polyline, pathWidth: bounds.width, pathHeight: bounds.height }),
			rotation,
			flipHorizontal,
			flipVertical,
			hidden: visibilityHidden || undefined,
			text: textResult?.text,
			textStyle: textResult?.textStyle,
			textSegments: textResult?.textSegments,
			rawXml: node,
		};

		return element;
	} catch (e) {
		console.warn(`[pptx] Skipping VML element (${tag}):`, e);
		return null;
	}
}

/**
 * Parse a `v:group` element as a {@link GroupPptxElement}.
 * Groups contain nested VML shapes and apply a coordinate transform.
 */
function parseVmlGroup(
	node: XmlObject,
	idPrefix: string,
	index: number,
	depth: number,
	parent?: VmlTypeLookup<XmlObject>,
): GroupPptxElement | null {
	try {
		const id = `${idPrefix}vml-group-${index}`;
		const styleMap = parseVmlStyle(String(node['@_style'] || ''));
		const bounds = extractVmlBounds(styleMap);

		const coordOrigin = String(node['@_coordorigin'] || '0,0');
		const coordSize = String(node['@_coordsize'] || '');
		// A missing coordinate reads as NaN, as the arithmetic on `undefined` did.
		const [originX = NaN, originY = NaN] = coordOrigin
			.split(/[\s,]+/)
			.map((s) => parseFloat(s) || 0);

		let childScaleX = 1;
		let childScaleY = 1;
		if (coordSize.length > 0) {
			const [csW = 0, csH = 0] = coordSize.split(/[\s,]+/).map((s) => parseFloat(s) || 0);
			if (csW > 0) {
				childScaleX = bounds.width / csW;
			}
			if (csH > 0) {
				childScaleY = bounds.height / csH;
			}
		}

		const children: PptxElement[] = [];
		const lookup = vmlShapeTypes(node, parent);
		for (const childTag of VML_SHAPE_TAGS) {
			const childNodes = node[childTag];
			if (!childNodes) {
				continue;
			}
			const arr = Array.isArray(childNodes) ? childNodes : [childNodes];
			for (let ci = 0; ci < arr.length; ci++) {
				const child = parseVmlElement(
					childTag,
					arr[ci] as XmlObject,
					`${id}-`,
					children.length,
					lookup,
					depth + 1,
				);
				if (child) {
					child.x = (child.x - originX) * childScaleX;
					child.y = (child.y - originY) * childScaleY;
					child.width *= childScaleX;
					child.height *= childScaleY;
					children.push(child);
				}
			}
		}

		if (children.length === 0) {
			return null;
		}
		const rotation = extractVmlRotation(styleMap);

		return {
			type: 'group',
			id,
			x: bounds.x,
			y: bounds.y,
			width: bounds.width || Math.max(...children.map((c) => c.x + c.width)),
			height: bounds.height || Math.max(...children.map((c) => c.y + c.height)),
			children,
			rotation,
			...extractVmlFlip(styleMap),
			rawXml: node,
		};
	} catch (e) {
		console.warn(`[pptx] Skipping VML group:`, e);
		return null;
	}
}

/**
 * Scan a parsed XML container (such as a shape tree) for any VML
 * shape elements and convert them to {@link PptxElement} instances.
 *
 * This is called from the shape tree parsing code to pick up VML
 * shapes that exist alongside (or instead of) DrawingML shapes.
 *
 * @param container - The parsed XML object to scan for VML elements
 * @param idPrefix - ID prefix for generated element IDs
 * @returns Array of parsed VML elements
 */
export function parseVmlElements(
	container: Record<string, unknown>,
	idPrefix: string = '',
): PptxElement[] {
	const elements: PptxElement[] = [];
	const lookup = vmlShapeTypes(container);

	for (const tag of VML_SHAPE_TAGS) {
		const nodes = container[tag];
		if (!nodes) {
			continue;
		}
		const arr = Array.isArray(nodes) ? nodes : [nodes];
		for (let i = 0; i < arr.length; i++) {
			const element = parseVmlElement(tag, arr[i] as XmlObject, idPrefix, elements.length, lookup);
			if (element) {
				elements.push(element);
			}
		}
	}

	return elements;
}
