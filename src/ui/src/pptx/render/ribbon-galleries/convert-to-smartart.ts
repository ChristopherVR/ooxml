/**
 * The pick of Home > Convert to SmartArt: the diagram that takes the text box's place. Loaded with
 * the picker (`on-demand.ts`).
 *
 * @module render/ribbon-galleries/convert-to-smartart
 */
import { fitSmartArtShapesToFrame, hasTextProperties } from 'ooxml-core/pptx';
import type { PptxElement, SmartArtPptxElement, TextStyle, XmlObject } from 'ooxml-core/pptx';

import { generateElementId } from '../element-clipboard';
import { groupElementParagraphs, readElementParagraphs } from '../outline-view';
import { smartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import type { RibbonGalleryApplyResult } from './gallery-types';
import { SMARTART_COLORS_GALLERY } from './smartart-colors-gallery';
import { applySmartArtDataPatch } from './smartart-gallery-patch';
import { SMARTART_STYLES_GALLERY } from './smartart-styles-gallery';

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
	const diagram = inDefaultStyle(
		{
			...identityOf(element),
			type: 'smartArt',
			smartArtData: { ...data, ...patch },
		},
		theme,
	);
	// Draws the shapes when no pick did.
	const smartArtData = applySmartArtDataPatch(diagram.smartArtData!, {}, { width, height }, id);
	const drawingShapes = fitSmartArtShapesToFrame(smartArtData.drawingShapes ?? [], width, height);
	return {
		kind: 'replaceElement',
		elementId: element.id,
		elements: [{ ...diagram, smartArtData: { ...smartArtData, drawingShapes } }],
	};
}

/**
 * PowerPoint's Convert to SmartArt gives the diagram "Colored Fill - Accent 1" and "Simple Fill"
 * (`colors/accent1_2`, `quickstyle/simple1`, measured in PowerPoint 16.0), in the deck's colours.
 */
function inDefaultStyle(
	diagram: SmartArtPptxElement,
	theme: Readonly<Record<string, string>> | undefined,
): SmartArtPptxElement {
	let styled = diagram;
	const picks = [
		// The colours first: the pick draws the shapes, in the definition's colours.
		[SMARTART_COLORS_GALLERY, 'accent1_2'],
		[SMARTART_STYLES_GALLERY, 'simple1'],
	] as const;
	for (const [gallery, id] of picks) {
		const result = gallery.apply(id, { element: styled, themeColorMap: theme });
		if (result?.kind === 'element') {
			styled = { ...styled, ...(result.patch as Partial<SmartArtPptxElement>) };
		}
	}
	return styled;
}
