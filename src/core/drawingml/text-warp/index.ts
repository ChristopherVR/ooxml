/**
 * The `prstTxWarp` envelope: each preset's top and bottom paths (transcribed guide formulas), and
 * the point mapping that bends a laid-out text block between them, as PowerPoint and Word draw
 * warped text. Format-neutral and DOM-free: the PowerPoint UI and the Word PDF export both map
 * their glyph outlines through `createEnvelopeWarp`. The `ooxml-core/drawingml/text-warp` subpath,
 * kept out of the `drawingml` entry so only the painters that warp text load it.
 */
export * from './closed-paths';
export * from './envelope-curves';
export * from './envelope-map';
export * from './polygon-clip';
export * from './preset-definitions';
export * from './preset-definitions-extra';
export * from './preset-sampler';
export * from './glyph-slicing';
export * from './envelope-rows';
export * from './adjustment-handles';
