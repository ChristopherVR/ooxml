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
import type { PptxElement } from 'ooxml-core/pptx';
import { hasTextProperties } from 'ooxml-core/pptx';

import { generateElementId } from '../element-clipboard';
import { canInteractWithElement } from '../element-locks';
import { readElementParagraphs } from '../outline-view';
import { smartArtBuiltinLayouts } from '../smartart-builtin-layouts';
import type { RibbonGalleryModule } from './gallery-module';
import { applySmartArtDataPatch } from './smartart-gallery-patch';

/** True when `element` is an unlocked text box or shape that holds some text. */
export function canConvertToSmartArt(element: PptxElement | null | undefined): boolean {
	return (
		element !== null &&
		element !== undefined &&
		hasTextProperties(element) &&
		canInteractWithElement(element, 'changeShapeType') &&
		readElementParagraphs(element).some((paragraph) => paragraph.text.trim() !== '')
	);
}

export const CONVERT_TO_SMARTART_GALLERY: RibbonGalleryModule = {
	build(ctx) {
		return {
			id: 'convertToSmartArt',
			labelKey: 'pptx.gallery.convertToSmartArt.title',
			label: 'Convert to SmartArt',
			disabled: !canConvertToSmartArt(ctx.element),
			// The layouts are offered by the picker dialog, not as tiles in the ribbon.
			sections: [],
		};
	},
	apply(itemId, ctx) {
		const element = ctx.element;
		const library = smartArtBuiltinLayouts();
		if (!element || !library || !canConvertToSmartArt(element)) {
			return null;
		}
		const id = generateElementId();
		const data = library.textSmartArtData(readElementParagraphs(element), itemId, id);
		if (!data) {
			return null;
		}
		const { x, y, width, height } = element;
		return {
			kind: 'replaceElement',
			elementId: element.id,
			elements: [
				{
					type: 'smartArt',
					id,
					name: 'SmartArt',
					x,
					y,
					width,
					height,
					smartArtData: applySmartArtDataPatch(data, {}, { width, height }, id),
				},
			],
		};
	},
};
