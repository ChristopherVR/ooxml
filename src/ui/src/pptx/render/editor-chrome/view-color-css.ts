import { VIEW_COLOR_MODE_ATTRIBUTE, viewColorFilter } from '../view-color-mode';

/**
 * View > Color/Grayscale: the print filter on the slide stage and the thumbnails of the editing
 * view. The filter sits on the slide itself, not on the viewport, because some viewers present
 * inside the editing viewport: the slide show is excluded by its `data-pptx-presenting` mark.
 */
const SURFACES =
	'[data-pptx-viewport] [aria-roledescription="slide"]:not([data-pptx-presenting], [data-pptx-presenting] *), [data-pptx-chrome="slide-list"]';
export const EDITOR_VIEW_COLOR_CSS = `
  [${VIEW_COLOR_MODE_ATTRIBUTE}="grayscale"] :is(${SURFACES}) { ${viewColorFilter('grayscale')} }
  [${VIEW_COLOR_MODE_ATTRIBUTE}="blackAndWhite"] :is(${SURFACES}) { ${viewColorFilter('blackAndWhite')} }
`;
