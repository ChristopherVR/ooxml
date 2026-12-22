/**
 * Home > Convert to SmartArt: the selected text box's paragraphs, with their levels, become a
 * SmartArt graphic in the chosen built-in layout, in the text box's place and at its size.
 *
 * The control opens the shared SmartArt picker (`web-components/convert-to-smartart-dialog`),
 * which loads the lazy layout library, and picks a layout id here; the pick is an ordinary
 * `replaceElement` result, so each binding commits it as one undo step.
 *
 * @module render/ribbon-galleries/convert-to-smartart-gallery
 */
import type { PptxElement, PptxSlide, SmartArtPptxElement, XmlObject } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { generateElementId } from '../element-clipboard';
import { canInteractWithElement } from '../element-locks';
import { readElementParagraphs } from '../outline-view';
import { smartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import type { RibbonGalleryModule } from './gallery-module';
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

/** A diagram cannot sit inside a group, so text there is not converted. */
const isGrouped = (id: string, slide: Pick<PptxSlide, 'elements'> | null | undefined): boolean => {
	const holds = (elements: readonly PptxElement[] | undefined): boolean =>
		Boolean(
			elements?.some(
				(entry) => entry.id === id || (entry.type === 'group' && holds(entry.children)),
			),
		);
	return Boolean(slide?.elements.some((entry) => entry.type === 'group' && holds(entry.children)));
};

/** `MAX_TEXT_SMARTART_NODES` of the lazy layout library, which this module must not load. */
export const MAX_SMARTART_PARAGRAPHS = 300;

/**
 * True when `element` is an unlocked text box or shape that holds some text. An equation has no
 * place in a diagram's text, so a box with one is refused rather than losing it.
 */
export function canConvertToSmartArt(
	element: PptxElement | null | undefined,
	slide?: Pick<PptxSlide, 'elements'> | null,
): boolean {
	if (!element || !hasTextProperties(element)) return false;
	const filled = readElementParagraphs(element).filter(({ text }) => text.trim() !== '').length;
	return (
		filled > 0 &&
		filled <= MAX_SMARTART_PARAGRAPHS &&
		!element.textSegments?.some((segment) => segment.equationXml) &&
		canInteractWithElement(element, 'changeShapeType') &&
		!isGrouped(element.id, slide)
	);
}

/** Diagram text is plain, so links would go: the picker says so before the pick. */
const hasLinks = (element: PptxElement | null): boolean =>
	Boolean(
		element &&
		hasTextProperties(element) &&
		element.textSegments?.some(
			({ style }) => style?.hyperlink ?? style?.hyperlinkAction ?? style?.hyperlinkMouseOver,
		),
	);

export const CONVERT_TO_SMARTART_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		return {
			id: 'convertToSmartArt',
			labelKey: 'pptx.gallery.convertToSmartArt.title',
			label: 'Convert to SmartArt',
			disabled: !canConvertToSmartArt(ctx.element, ctx.activeSlide),
			// The layouts are offered by the picker dialog, not as tiles in the ribbon.
			sections: [],
			...(hasLinks(ctx.element) && {
				noticeKey: 'pptx.gallery.convertToSmartArt.linksLost',
			}),
		};
	},
	apply(itemId, ctx) {
		const element = ctx.element;
		const library = smartArtBuiltinLayouts();
		if (!element || !library || !canConvertToSmartArt(element, ctx.activeSlide)) {
			return null;
		}
		const id = generateElementId();
		const data = library.textSmartArtData(readElementParagraphs(element), itemId, id);
		if (!data) {
			return null;
		}
		const { width, height } = element;
		return {
			kind: 'replaceElement',
			elementId: element.id,
			elements: [
				{
					...identityOf(element),
					type: 'smartArt',
					smartArtData: applySmartArtDataPatch(data, {}, { width, height }, id),
				},
			],
		};
	},
};
