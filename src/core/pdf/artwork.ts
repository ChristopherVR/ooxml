/**
 * What only pages with clipped artwork, shadings or patterns need, in one module, so that the
 * content reader loads it once and the code it shares with it stays in few files.
 */
export { clipPath, cutPainted } from './content-cut';
export { meshPicture } from './content-mesh';
export { clipPicture } from './picture-clip';
export { readPdfPattern, readPdfShading } from './shading';
