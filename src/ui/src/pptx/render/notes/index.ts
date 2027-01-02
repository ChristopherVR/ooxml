/**
 * Rich speaker-notes editor: framework-agnostic logic shared by the React, Vue,
 * and Angular bindings. The contentEditable view layer + reactive wiring stays
 * per binding; everything here (segment/paragraph maths, HTML serialise/parse,
 * caret-aware toolbar commands, print document) is pure or framework-neutral
 * DOM.
 *
 * `escapeHtml` is intentionally NOT re-exported here: the shared
 * `export/print-document` module already exports that name and a duplicate star
 * export would make it ambiguous. Notes modules import it directly.
 */

export type { NotesParagraph, NotesEditorMode, NotesInlineCommand } from './notes-utils';
export {
	DEBOUNCE_MS,
	EXPANDED_MAX_HEIGHT,
	PX_TO_PT,
	MAX_INDENT_LEVEL,
	INDENT_PX,
	createPlainNotesSegments,
	editPlainNotes,
	segmentsToPlainText,
	normalizeSegments,
	parsePt,
	segmentsToParagraphs,
	paragraphsToSegments,
	getCurrentParagraphIndex,
} from './notes-utils';
export { seedNotesEditor, segmentsToEditorHtml, parseSegmentsFromRichEditor } from './notes-html';
export type { NotesLevelStyleDescriptor } from './notes-style-cascade';
export {
	DEFAULT_NOTES_FONT_SIZE_PT,
	resolveNotesLevelStyle,
	applyNotesLevelDefaults,
	resolveNotesSchematicBodyFontSizePx,
} from './notes-style-cascade';
export type { NotesEditState, NotesParagraphCommand } from './notes-editor';
export {
	resolveNotesSegments,
	defaultRichEnabled,
	notesFieldPlaceholderKey,
	NOTES_EQUATION_HINT_ID,
	notesEquationHintKey,
	readEditorSegments,
	applyParagraphCommand,
	applyInlineCommand,
	normalizeNotesLinkUrl,
	insertHyperlinkAtSelection,
	handleEditorAnchorClick,
} from './notes-editor';
export { withPendingNotes } from './pending-notes';
export { NotesFieldSession, notesSlideIndex } from './notes-field-session';
export type { NotesEdit } from './notes-field-session';
export { buildNotesPrintHtml } from './notes-print';
export { handleNotesFieldKey } from './notes-keys';
export { NotesEquationDialog } from './notes-equation-dialog';
export { replaceEquation } from './notes-equation-edit';
export type { NotesEquationRequest } from './notes-equation-dialog';
export type { NotesPageChange, NotesPageLayout, NotesPageViewState } from './notes-page';
