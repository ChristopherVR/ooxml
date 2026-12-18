// Surface every published framework package re-exports next to its component, so an application
// needs no second package to build a workbook model, configure the editor or open an .xlsx,
// legacy .xls or .csv file (the model API comes from `@christophervr/xlsx-core`, which installs
// with the editor).
export * from '@christophervr/xlsx-core';
export * from 'xlsx-web-component';
export {
	csvToWorkbook,
	detectWorkbookFormat,
	LegacyXlsError,
	loadLegacyXls,
	loadWorkbook,
	parseCsv,
	saveWorkbook,
	sheetToCsv,
} from '@christophervr/xlsx-core/load';
export type { WorkbookFormat } from '@christophervr/xlsx-core/load';
export type {
	EditorBinding,
	EditorEventOptions,
	EditorHandle,
	EditorOptions,
	EditorProps,
	SpreadsheetEditorState,
} from './index';

export { mountEditorSurface, type SurfaceOptions } from './index';
/** One assistant shared by several editors: pass it to each hook as `bridge`, with distinct ids. */
export { createAssistantBridge } from 'ooxml-ui/bindings/assistant';
export type {
	AssistantBridge,
	AssistantState,
	EditorAssistantOptions,
	PendingEdit,
} from 'ooxml-ui/bindings/assistant';
export type { CollaborationOwner, EditorCollaborationState } from 'ooxml-ui/bindings/collaboration';
export type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';
