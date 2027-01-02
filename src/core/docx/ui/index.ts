export * from './backstage-focus';
export * from './break-note-schema';
export * from './ruby-schema';
export * from './collaboration-authority';
export * from './collaboration-identity';
export * from './collaboration-protocol';
export * from './collaboration';
export { provideStoryMerge } from './list-step';
export * from './comment-commands';
export { shownCommentContent, withCommentParagraphs } from '../comment-paragraphs';
export type { CommentBlock, CommentItem, CommentPicture } from '../comment-content-model';
export { commentPointNodeSpec } from './comment-point';
export * from './comment-anchors';
export * from './comment-history';
export {
	COPIED_COMMENTS_META,
	commentLifecyclePlugin,
	type CommentThreadStore,
	pastedCommentsOf,
	type PastedComments,
	wholeComments,
} from './comment-lifecycle';
export * from './yjs-collaboration';
export * from './yjs-media';
export * from './yjs-room-contents';
export * from './same-writing';
export * from './yjs-comments';
export * from './yjs-presence';
export * from './defined';
export * from './dirty-state';
export * from './field-atomic';
export { fieldClipboardSlice, pastedFieldSlice } from './field-clipboard';
// The readers of a pasted table's look: for the editor, not part of the stable `ooxml-core/docx`.
export { readTablesOfHtml } from '../clipboard/page-tables';
export {
	pastedTable,
	type PastedCell,
	type PastedRow,
	type PastedTable,
} from '../clipboard/pasted-table';
export {
	CELL_DATA,
	ROW_DATA,
	TABLE_DATA,
	parseClipboardData,
	readClipboardCell,
	readClipboardRow,
	readClipboardTable,
	type ClipboardCell,
	type ClipboardRow,
	type ClipboardTable,
} from '../clipboard/table-data';
export * from './field-guard';
export * from './table-structure-guard';
export { cellKeyOf, keysOf, slotsOf, type Slot } from './table-slots';
export { cellTextSelectionPlugin, replaceInCell } from './cell-text-selection';
export * from '../table-grid';
export * from '../table-insert-selected';
export * from '../table-structure';
export { DEFAULT_TABLE_LOOK } from '../table-defaults';
export * from '../table-structure-merge';
export * from '../table-structure-split';
export * from '../table-structure-shift';
export * from '../table-draw';
export * from '../table-erase';
export type { IdFactory } from '../table-structure-cells';
export * from './field-results';
export { emptySimpleFieldResult } from './simple-field-input';
export * from './header-footer-history';
export { sectionLayoutOf } from './section-part-data';
export { sectionEndsAfter } from './section-ends';
export { drawingField, shapeOf, textBoxOf } from './drawing-attributes';
export { checkedBlocks, leftOut } from './story-data';
export * from './hard-break-command';
export * from './link-commands';
export * from './run-format-command';
export * from './note-parts';
export { levelsForCopy } from '../list-levels';
export { drawingCopy, storyCopy, type DrawingCopyOptions } from '../drawing-copy';
export { drawingTexts, isDrawingObject, withoutBookmarks } from '../drawing-stories';
export type { CarriedCopy, CarriedDrawing } from '../carried-drawings';
export { copiedRanges, type CutRanges } from './cut-anchors';
export { fromRoom, isPasteOrDrop } from './pasted-ranges';
export {
	noteReferenceText,
	withoutReferences,
	withReferences,
	type PastedReferences,
} from './pasted-references';
export { isModelledDrawing } from '../placeholder-drawing';
export { isKeptDrawing, isRepeatable } from '../kept-drawing';
export { runWithDrawingText } from './shared-drawing-markup';
export { equationEdited, ownMarkup, withOwnMarkup, type OwnMarkup } from './shared-markup';
export { pastedEquation } from '../equation-content';
export { inlineRunFormattingAttrs, inlineRunPropertiesDomAttrs } from './inline-run-properties';
export { runFormatFromData } from './run-properties-data';
export { isSharedDocument, sharedNoteId } from './shared-document';
export * from './inline-content-schema';
export * from './picture-float-style';
export { changedText } from '../../drawingml/text-spread';
export * from '../office-word-art';
export * from '../wrap-outline';
export { chartNodeSpec, nodeChart, svgMarkupSpec } from './chart-spec';
export * from './chart-commands';
export * from './ligature-style';
export * from './text-effect-style';
export { isEffectOff } from '../text-effect-color';
export * from './character-border';
export * from './node-numbering';
export * from './paragraph-attributes';
export { blockControlsOf, wholeBlockControls } from './content-control-paste';
export * from './review-schema';
export * from './review-settings';
export * from './command-history';
export * from './review-commands';
export * from './table-property-revision';
export { formattingRevision } from './review-formatting';
export { paragraphFormattingRevision } from './review-paragraph-formatting';
export * from './track-changes-mode';
export * from './toggle-format';
export * from './customization';
export * from './ribbon-action-ids';
export * from './outline';
export * from './outline-tracked';
export * from './ribbon-colors';
export * from './ribbon-legacy-labels';
export * from './json-values';
export * from './run-compare';
export * from './run-extra-mark';
export * from './run-marks';
export * from './run-adapter';
export * from './anchor-mapping';
export * from './anchor-offsets';
export * from '../text-anchors';
export * from '../range-rules';
export { paragraphMarkRun } from '../paragraph-mark';
export * from './run-mark-properties';
export * from './schema-marks';
export * from './smartart-theme';
export * from './smartart-approximate';
export * from './table-render';
export { readCellSpacingView, writtenCellSpacing } from './cell-spacing-view';
export * from './paragraph-box-groups';
export * from './table-cell-views';
export * from './table-visuals';
export * from './theme/css-vars';
export * from './theme/defaults';
export * from './theme/element';
export * from './theme/types';
export { resolveThemeFontReference } from '../default-theme';
export * from './word-count';
export * from './zoom-fit';
export * from './content-control-commands';
export * from './content-control-insert';
export * from './content-control-guard';
export { controlOccurrences } from './content-control-occurrences';
export { changesContentControlTags } from './content-control-tag-changes';
export * from './content-control-spans';
export * from './reveal-range';
export * from './field-shading-ranges';
export * from './editable-control-ranges';
export * from './selection-range';
export * from './symbol-font';
export * from './positional-tab-input';
export * from './form-field-commands';
export * from './form-field-guard';
export { replaceFormText } from './form-text-format';
export * from '../find-syntax';
export * from '../find-pattern';
export * from '../find-replacement';
export * from '../find-stories';
export * from '../find-format-criteria';
export * from '../find-format';
export {
	replaceFormattedMatches,
	type ReplaceFormatOptions,
	type ReplaceFormatResult,
} from '../find-format-replace';
export * from '../find-format-document';
export * from './edit-restriction';
export { hasEditableText } from './story-exceptions';
export { markGenerated } from './generated-formatting';
export * from './restricted-controls';
export { EQUATION_GALLERY, type GalleryEquation } from '../../math/equation-gallery';
export { EQUATION_LABELS } from '../../math/equation-labels';
export { EQUATION_UI_STRINGS } from '../../math/equation-strings';
/** Load table editing tools and gallery presets when a table command needs them. */
/** Loads the code that takes drawings which only their markup describes to another document. */
export const loadCarriedDrawings = () => import('#carried-drawings');

export const loadWordTableTools = () => import('./table-tools');
export type WordTableTools = Awaited<ReturnType<typeof loadWordTableTools>>;
export type {
	ColumnDragMode,
	MovedColumnEdge,
	TableAutoFit,
	TableSort,
	TableTextSeparator,
} from './table-tools';
/** Load the items, insertion and placeholder picture of repeating section and picture controls. */
export const loadRepeatingSections = () => import('../content-controls/editing');
export type RepeatingSections = Awaited<ReturnType<typeof loadRepeatingSections>>;
export type { SectionItemEdit, SectionItemRefusal } from '../content-controls/section-items';
export const loadWordReferences = () => import('../references');
export type WordReferences = Awaited<ReturnType<typeof loadWordReferences>>;
export type {
	Bibliography,
	BibliographyAuthor,
	BibliographySource,
	BibliographyStyle,
	CitationOptions,
	IndexLeader,
	IndexOptions,
	ReferencePage,
	ReferenceTable,
	SourceField,
} from '../references';
/** Word's tab-leader grid and small-caps rules, which Print Layout draws with (#449, #450). */
export { leaderCharacter, tabLeaderRun, type TabLeaderRun } from '../layout/tab-leader';
export { leaderOriginPx } from '../layout/leader-origin';
export { smallCapsRuns, smallCapsSizePt } from '../caps-display';
export * from './editor-fields';
export * from './field-edits';
export * from './field-links';
export * from './paragraph-theme-colors';
export * from '../theme-picker';
export { paragraphMarkRevision } from './review-paragraph-marks';
export * from './table-cell-marks';
export * from '../border-theme';
export { displayedPageColor } from '../page-background';
export { pageGradientSvg, type PageFill } from '../page-fill';
export { pagePatternSvg, type PagePattern } from '../page-pattern';
export * from './track-table-rows';
export * from './review-table-rows';
