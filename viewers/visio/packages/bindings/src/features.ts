// The framework-neutral names of the binding features (collaboration, assistant, defaults) that
// every framework package exports beside its own hooks.
export { createAssistantBridge } from 'ooxml-ui/bindings/assistant';
export type {
	AssistantBridge,
	AssistantState,
	EditorAssistantOptions,
	PendingEdit,
} from 'ooxml-ui/bindings/assistant';
export type { CollaborationOwner, EditorCollaborationState } from 'ooxml-ui/bindings/collaboration';
export type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';
