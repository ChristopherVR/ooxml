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
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { onDemand } from '../../on-demand-loader';
import { canInteractWithElement } from '../element-locks';
import { readElementParagraphs } from '../outline-view';
import type { RibbonGalleryModule } from './gallery-module';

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

/** A diagram's text has no links here, so they would go: the picker says so before the pick. */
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
		// The picker that offers the layouts brings the conversion with it.
		return element && canConvertToSmartArt(element, ctx.activeSlide)
			? (onDemand()?.convertTextToSmartArt(element, itemId, ctx.themeColorMap) ?? null)
			: null;
	},
};
