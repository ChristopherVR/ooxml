import {
	SLIDE_FRAME_ATTRIBUTE,
	VIEW_COLOR_MODE_ATTRIBUTE,
	viewColorFilter,
} from '../view-color-mode';

/**
 * View > Color/Grayscale: the print filter around the slide and on the thumbnails of the editing
 * view. The bindings mark the element around the slide, so the sheet needs no `:has()`.
 */
const SURFACES = `[data-pptx-viewport] [${SLIDE_FRAME_ATTRIBUTE}], [data-pptx-chrome="slide-list"]`;
export const EDITOR_VIEW_COLOR_CSS = `
  [${VIEW_COLOR_MODE_ATTRIBUTE}="grayscale"] :is(${SURFACES}) { ${viewColorFilter('grayscale')} }
  [${VIEW_COLOR_MODE_ATTRIBUTE}="blackAndWhite"] :is(${SURFACES}) { ${viewColorFilter('blackAndWhite')} }
`;
