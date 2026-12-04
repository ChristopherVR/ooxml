/**
 * The webfont fallback every product shares: the browser half (`webfonts-browser.ts`: whether a
 * family is installed, the managed `<link>`, the bounded wait) and the catalogue half
 * (`webfont-request.ts`: which families the Google Fonts catalogue serves, the stylesheet, the
 * early stylesheet and `prepareWebfonts`). PowerPoint, which draws with the catalogue, imports
 * both here; Word, Excel and Visio import the browser half and load the catalogue half through
 * `webfonts-lazy.ts` only when downloads are on.
 *
 * @module fonts/webfonts
 */
export * from './webfont-request';
export * from './webfonts-browser';
