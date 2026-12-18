// Surface every published framework package re-exports next to its component, so an application
// needs no second package to build a document model, configure the editor or open a DOCX / legacy
// .doc file (the model API comes from `docx-core`, which installs with the editor).
export * from 'docx-core';
export * from 'docx-web-component';
export type { ReviewDisplayMode } from 'docx-core';
export { detectDocumentFormat, loadDocument } from 'ooxml-core/docx/load';
export type { DocumentFormat } from 'ooxml-core/docx/load';
export type {
	EditorBinding,
	EditorEventOptions,
	EditorHandle,
	EditorLifecycleOptions,
	EditorOptions,
	EditorProps,
	WordEditorState,
} from './index';

// Features beside the editor: the hooks are in each framework's entry, these names are the same in
// every package. One `createAssistantBridge()` serves several editors.
export { createAssistantBridge } from 'ooxml-ui/bindings/assistant';
export type {
	AssistantBridge,
	AssistantState,
	EditorAssistantOptions,
	PendingEdit,
} from 'ooxml-ui/bindings/assistant';
export type { CollaborationOwner, EditorCollaborationState } from 'ooxml-ui/bindings/collaboration';
export type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';

export { mountEditorSurface, type SurfaceOptions } from './index';
