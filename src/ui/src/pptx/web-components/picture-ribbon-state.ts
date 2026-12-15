import type { PptxElement, PptxImageLikeElement, PptxSlide } from 'ooxml-core/pptx';
import { canInteractWithElement } from '../render/element-locks';

export interface PictureRibbonState {
	element: PptxElement | null | undefined;
	/** Every selected element id; Picture Layout converts each selected picture. */
	selectedIds?: readonly string[] | undefined;
	editable: boolean;
	/** File > Options > Advanced, shared with the inspector's chart data grid. */
	followDataPoint?: boolean | undefined;
	translate: (key: string) => string;
	patch: (id: string, patch: Partial<PptxElement>) => void;
	/** Open and focus the description section of the selected object. */
	altText?: ((section: 'picture' | 'altText') => void) | undefined;
	selectionPane?: (() => void) | undefined;
	loadImage?: ((path: string) => Promise<string | undefined>) | undefined;
	/** The active slide scopes multi-object edits even when slides reuse shape IDs. */
	slideIndex?: number | undefined;
	slides?: readonly PptxSlide[] | undefined;
	updateSlides?: ((update: (slides: PptxSlide[]) => PptxSlide[]) => void) | undefined;
}

export type PictureStripGroup =
	| 'picture-adjust'
	| 'picture-styles'
	| 'picture-accessibility'
	| 'picture-arrange';

export function canEditPicture(element: PptxImageLikeElement): boolean {
	return canInteractWithElement(element, 'select') && !('liveFeed' in element && element.liveFeed);
}

export function canProcessPictureRaster(picture: PptxImageLikeElement): boolean {
	if (picture.svgData || picture.svgPath) return false;
	if (picture.imageDataEdited) return true;
	if (
		picture.imagePath &&
		(!/\.(?:png|jpe?g)$/iu.test(picture.imagePath) ||
			/^(?:[a-z][a-z\d+.-]*:|\/\/)/iu.test(picture.imagePath))
	)
		return false;
	return Boolean(
		picture.imagePath ||
		picture.imageData?.startsWith('blob:') ||
		/^data:image\/(?:png|jpe?g);base64,/iu.test(picture.imageData ?? ''),
	);
}
