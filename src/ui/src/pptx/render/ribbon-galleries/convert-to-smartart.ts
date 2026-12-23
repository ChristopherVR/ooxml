/**
 * The pick of Home > Convert to SmartArt: the diagram that takes the text box's place. Loaded with
 * the picker (`on-demand.ts`).
 *
 * @module render/ribbon-galleries/convert-to-smartart
 */
import { hasTextProperties } from 'ooxml-core/pptx';
import type { PptxElement, SmartArtPptxElement, TextStyle, XmlObject } from 'ooxml-core/pptx';

import { generateElementId } from '../element-clipboard';
import { groupElementParagraphs, readElementParagraphs } from '../outline-view';
import { smartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import type { RibbonGalleryApplyResult } from './gallery-types';
import { applySmartArtDataPatch } from './smartart-gallery-patch';

/**
 * What the diagram takes over from the text box. It keeps the ids, so animations and
 * attached connectors still find it, and its name, alternative text and click actions. A content
 * placeholder stays one; other placeholder types (a title) cannot hold a diagram.
 */
function identityOf(element: PptxElement): Omit<SmartArtPptxElement, 'type' | 'smartArtData'> {
	const { id, x, y, width, height, shapeId, name, hidden, actionClick, actionHover } = element;
	const { altText, title } = element as { altText?: string; title?: string };
	const nvSpPr = element.rawXml?.['p:nvSpPr'] as XmlObject | undefined;
	const nvPr = nvSpPr?.['p:nvPr'] as XmlObject | undefined;
	const ph = nvPr?.['p:ph'];
	const placeholderXml = (typeof ph === 'object' ? ph : {}) as XmlObject;
	const type = String(placeholderXml['@_type'] ?? 'obj');
	const keepsPlaceholder = ph !== undefined && (type === 'obj' || type === 'dgm');
	return {
		id,
		x,
		y,
		width,
		height,
		name: name ?? 'SmartArt',
		...(shapeId !== undefined && { shapeId }),
		...(hidden !== undefined && { hidden }),
		...(actionClick && { actionClick }),
		...(actionHover && { actionHover }),
		...(altText !== undefined && { altText }),
		...(title !== undefined && { title }),
		...(keepsPlaceholder && {
			placeholderXml: { ...placeholderXml },
			placeholderType: element.placeholderType,
		}),
	};
}

/** The paragraphs of the text box, with the look of each piece of text. */
function formattedParagraphs(element: PptxElement) {
	const groups = groupElementParagraphs(element);
	const boxColour = hasTextProperties(element) ? element.textStyle?.color : undefined;
	// A new text box writes its own colour on every run; that one is not a choice for these words.
	const own = (style: TextStyle | undefined) =>
		style && !style.inheritedRunStyle && !style.colorRef && style.color === boxColour
			? { ...style, color: undefined }
			: style;
	return readElementParagraphs(element).map((paragraph, index) => ({
		...paragraph,
		runs: groups[index]?.content.map(({ text, style, isLineBreak }) => ({
			text: isLineBreak ? ' ' : text,
			style: own(style),
		})),
	}));
}

/** Replace `element` with its paragraphs in the built-in layout `layoutId`, in the deck's `theme`. */
export function convertTextToSmartArt(
	element: PptxElement,
	layoutId: string,
	theme?: Readonly<Record<string, string>>,
): RibbonGalleryApplyResult | null {
	const id = generateElementId();
	const data = smartArtBuiltinLayouts()?.textSmartArtData(
		formattedParagraphs(element),
		layoutId,
		id,
	);
	if (!data) return null;
	const { width, height } = element;
	const patch = theme?.lt1 ? { themeLightColor: theme.lt1 } : {};
	return {
		kind: 'replaceElement',
		elementId: element.id,
		elements: [
			{
				...identityOf(element),
				type: 'smartArt',
				smartArtData: applySmartArtDataPatch(data, patch, { width, height }, id),
			},
		],
	};
}
