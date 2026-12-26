/**
 * Build entry, not exported by the package: it gives the editors of embedded objects a chunk of
 * their own (see `tsup.pptx.config.ts`).
 *
 * The bundler puts files in one chunk when the same entries reach them. The engine and the
 * converter are named here too, so that this entry sets apart only the editors, and does not split
 * the small helpers they share with the engine into further chunks.
 */
export * from './core/utils/ole-edit-api';
export { PptxHandler } from './core/PptxHandler';
export * from './converter';
