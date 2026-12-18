import { VIEW_COLOR_MODE_ATTRIBUTE, viewColorFilter } from '../view-color-mode';

/**
 * View > Color/Grayscale: the print filter on the slide stage and the thumbnails of the editing
 * view. The filter sits on the element around the slide, never on the slide: some viewers export
 * the live slide, and its own filter would colour the picture (and turn a PDF page into one). Some
 * also present inside the editing viewport, so nothing in or around the slide show is matched.
 */
const SHOW = '[data-pptx-presenting]';
const SURFACES =
	`:is([data-pptx-viewport], [data-pptx-viewport] *):has(> [aria-roledescription="slide"])` +
	`:not(${SHOW}, ${SHOW} *, :has(${SHOW})), [data-pptx-chrome="slide-list"]`;
export const EDITOR_VIEW_COLOR_CSS = `
  [${VIEW_COLOR_MODE_ATTRIBUTE}="grayscale"] :is(${SURFACES}) { ${viewColorFilter('grayscale')} }
  [${VIEW_COLOR_MODE_ATTRIBUTE}="blackAndWhite"] :is(${SURFACES}) { ${viewColorFilter('blackAndWhite')} }
`;
