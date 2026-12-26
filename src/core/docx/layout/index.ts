// Framework-neutral, DOM-free pagination engine for DocumentModel. Approximates Word pagination; it does not claim Word layout parity.
export * from './units';
export * from './measure';
export { angsanaNewWidthEm } from './angsana-new';
export { symbolBulletWidthEm } from '../symbol-bullets';
export { contentControlTagMetrics } from './content-control-tag-metrics';
export * from './content-control-tag-shape';
export { ligatureCss } from './ligatures';
export * from './text-breaks';
export * from './input';
export * from './result';
export * from './spaced-row-paint';
export * from './page-fields';
export { printBlockPages } from './print-block-pages';
export { fieldPageLookup } from './page-references';
export {
	fieldCodeKey,
	showsFieldCodes,
	withFieldCodeRuns,
	type FieldCodeDisplay,
} from './field-code-runs';
export * from './page-style-refs';
export { layoutParagraph, type ParagraphLayoutResult } from './paragraph-layout';
export { adjustForWidowOrphan, suppressesSpacing, widowControlEnabled } from './keep-rules';
export { layoutRow, splitRowAtHeight, type RowLayout, type RowSplit } from './table-layout';
export { PageCursor } from './page-cursor';
export { placeParagraph, type ParagraphPlacement } from './flow-paragraph';
export { placeTable } from './flow-table';
export { layoutSections } from './page-flow';
export { adaptDocumentModel } from './adapter';
export { sourceLengthOf } from './paragraph-tokens';
export {
	importedContentPlaces,
	isImportedName,
	withImportedContent,
	type ImportedContent,
	type ImportedContentPlace,
} from '../imported-content';
export { border as layoutBorder } from './adapt-table';
export { paragraphFloats } from './adapt-floats';
export { shapePaint } from './shape-paint';
export {
	createTextBoxLayouts,
	layoutTextBoxChain,
	type TextBoxLayout,
	type TextBoxLayouts,
} from './text-box-layout';
export { layoutDocument, layoutDocumentModel, storyTextBoxLayouts } from './layout';
export { finalReviewStructure, originalReviewStructure } from '../review-final-structure';
export { reviewSourceLength, type LayoutReviewOptions } from './review-display';
export { floatPosition, floatOrigin, floatTopOnPage, FLOAT_WRAP_NOTE } from './floats';
export { positionFloats } from './position-floats';
export { paragraphBorderBands } from './adapt-paragraph-box';
export {
	borderShadowRects,
	paragraphShadowRects,
	type ParagraphShadowRect,
} from './paragraph-shadow';
export { kerningMode } from './paragraph-tokens';
export { cssFontStack, wordFaceVerticalMetrics, wordOwnVerticalMetrics } from './fonts';
export { legacyTextStartPx } from './legacy-marker';
export { createPageStories, type PlacedStory } from './story-flow';
export { collectDocxWebfontRuns } from './webfont-runs';
export { placeTab, type TabPlacement } from './tab-stops';
export { createLayoutSession, type LayoutSessionOptions } from './layout-session';
export { inkPaint } from './ink-paint';
