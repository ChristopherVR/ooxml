// One host application per framework around the real `WordEditor`, driven the same way by every
// feature test: it calls the collaboration and assistant hooks beside the editor, may sit below a
// defaults provider, and unmounts and mounts the editor on demand.
import type { ClockFieldDefaults, DocumentModel } from 'docx-core';
import type {
	DocxCollaborationOptions,
	DocxEditorElement,
	EditorThemeMode,
} from 'docx-web-component';
import type {
	AssistantCommands,
	AssistantState,
	EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import type {
	CollaborationCommands,
	EditorCollaborationState,
} from 'ooxml-ui/bindings/collaboration';
import type { OfficeDefaults } from 'ooxml-ui/bindings/defaults';
import { createWordAssistant, createWordCollaboration, mountEditor } from '../index';

export interface HostProps {
	/** Whether the editor is on the page. */
	show: boolean;
	/** The provider's value; without it at the start there is no provider. */
	defaults?: OfficeDefaults | undefined;
	theme?: EditorThemeMode | undefined;
	locale?: string | undefined;
	clockDefaults?: ClockFieldDefaults | undefined;
	documentModel?: DocumentModel | undefined;
	collaboration?: DocxCollaborationOptions | null | undefined;
	assistant?: EditorAssistantOptions | undefined;
}

export interface FeatureHost {
	collaboration(): EditorCollaborationState;
	sharing: CollaborationCommands<DocxCollaborationOptions>;
	assistant(): AssistantState;
	tools: AssistantCommands;
	/** What the hook that reads the provider sees; undefined where the framework has none. */
	defaults?(): OfficeDefaults;
	set(patch: Partial<HostProps>): Promise<void> | void;
	destroy(): void;
}
export type MountHost = (node: HTMLElement, props: HostProps) => Promise<FeatureHost> | FeatureHost;

export const editorOf = () => document.querySelector('docx-editor') as DocxEditorElement;

/** Vanilla: the mounted binding and the controllers; there is no tree, so no provider. */
export const vanilla: MountHost = (node, initial) => {
	let props = initial;
	let binding: ReturnType<typeof mountEditor> | undefined;
	const collaboration = createWordCollaboration();
	const assistant = createWordAssistant(props.assistant);
	const follow = (element: DocxEditorElement | null) => {
		collaboration.follow(element);
		assistant.follow(element);
	};
	const draw = () => {
		const { show, assistant: _options, defaults: _none, ...options } = props;
		if (!show) {
			// Before the editor goes, so the joined room is kept for the next one.
			follow(null);
			binding?.destroy();
			binding = undefined;
		} else if (binding) binding.update(options);
		else binding = mountEditor(node, options);
		assistant.update(props.assistant ?? {});
		if (binding) follow(binding.element);
	};
	draw();
	return {
		collaboration: collaboration.getSnapshot,
		sharing: collaboration,
		assistant: assistant.getSnapshot,
		tools: assistant,
		set(patch) {
			props = { ...props, ...patch };
			draw();
		},
		destroy() {
			assistant.release();
			collaboration.release();
			binding?.destroy();
		},
	};
};

/** The plain `<docx-editor>` element, with no binding at all. */
export const webComponent: MountHost = (node, initial) => {
	let props = initial;
	let element: DocxEditorElement | undefined;
	const collaboration = createWordCollaboration();
	const assistant = createWordAssistant(props.assistant);
	const draw = () => {
		if (!props.show) {
			for (const controller of [collaboration, assistant]) controller.follow(null);
			element?.stopCollaboration();
			element?.remove();
			element = undefined;
		} else if (!element) {
			element = document.createElement('docx-editor');
			if (props.documentModel) element.documentModel = props.documentModel;
			node.append(element);
		}
		if (element && 'collaboration' in props) element.collaboration = props.collaboration ?? null;
		if (element && 'clockDefaults' in props) element.clockDefaults = props.clockDefaults;
		if (element) for (const controller of [collaboration, assistant]) controller.follow(element);
	};
	draw();
	return {
		collaboration: collaboration.getSnapshot,
		sharing: collaboration,
		assistant: assistant.getSnapshot,
		tools: assistant,
		set(patch) {
			props = { ...props, ...patch };
			draw();
			// The host assigns the property when it changes, not on every draw.
			delete props.collaboration;
		},
		destroy() {
			assistant.release();
			collaboration.release();
			element?.stopCollaboration();
			element?.remove();
		},
	};
};
