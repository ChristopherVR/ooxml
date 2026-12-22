// What the Word editor loads the first time a repeating section, picture or gallery control is edited
// (`loadRepeatingSections` on the `ooxml-core/docx/ui` entry).
export { editSectionItem } from './section-items';
export type {
	SectionItemEdit,
	SectionItemOptions,
	SectionItemRefusal,
	SectionItemResult,
} from './section-items';
export { sectionDataLimits, type SectionDataLimits } from './section-data';
export { blocksInControls, controlGallery, galleryEntries, galleryNames } from './gallery-control';
export { insertRepeatingSection } from './wrap-section';
export type { WrapRefusal } from './wrap-section';
export {
	newPictureControl,
	placeholderPicture,
	placeholderPicturePng,
} from './picture-placeholder';
