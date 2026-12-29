import type { PptxElement, PptxImageLikeElement, PptxSlide } from 'ooxml-core/pptx';
import { canInteractWithElement } from '../render/element-locks';
import { pictureRasterDataMime, pictureSvgDataMime } from './picture-raster-data-url';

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
	/** The bytes of a package part, for what a drawing of it does not tell (EMF, WMF, TIFF). */
	loadPart?: ((path: string) => Promise<ArrayBuffer | undefined>) | undefined;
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

const RASTER_PATH = /\.(?:png|jpe?g|gif|bmp|webp|tiff?)$/iu;
const VECTOR_PATH = /\.(?:emf|wmf)$/iu;

/** An EMF or WMF picture: the slide shows a drawing of it, and it has no pixels of its own. */
export function isVectorPicture(picture: PptxImageLikeElement): boolean {
	if (picture.svgData || picture.svgPath) return false;
	if (picture.imageSourceData)
		return /^data:image\/(?:x-)?(?:emf|wmf)[;,]/iu.test(picture.imageSourceData);
	return !picture.imageDataEdited && VECTOR_PATH.test(picture.imagePath ?? '');
}

/** @param measureOnly The command needs the picture's size only, so a vector picture will do too. */
export function canProcessPictureRaster(
	picture: PptxImageLikeElement,
	measureOnly = false,
): boolean {
	if (picture.svgData || picture.svgPath) {
		if (!measureOnly) return false;
		return picture.svgData
			? picture.svgData.startsWith('blob:') || Boolean(pictureSvgDataMime(picture.svgData))
			: /^(?![a-z][a-z\d+.-]*:|\/\/).*\.svg$/iu.test(picture.svgPath!);
	}
	if (isVectorPicture(picture)) return measureOnly;
	const mime = pictureRasterDataMime(picture.imageData);
	if (picture.imageDataEdited) return true;
	if (
		picture.imagePath &&
		(!RASTER_PATH.test(picture.imagePath) ||
			/^(?:[a-z][a-z\d+.-]*:|\/\/)/iu.test(picture.imagePath))
	)
		return false;
	return Boolean(picture.imagePath || picture.imageData?.startsWith('blob:') || mime);
}
