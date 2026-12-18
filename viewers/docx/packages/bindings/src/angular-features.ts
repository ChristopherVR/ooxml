// The features beside the Word editor for Angular: collaboration, the assistant bridge, and the page's
// theme and locale defaults. The behaviour is `ooxml-ui/bindings`, which imports no Angular, so
// this file hands it Angular's own functions.
import {
	computed,
	DestroyRef,
	effect,
	inject,
	InjectionToken,
	signal,
	untracked,
	type Signal,
} from '@angular/core';
import type { DocxCollaborationOptions } from 'docx-web-component';
import {
	injectEditorAssistant,
	type AssistantState,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import {
	injectEditorCollaboration,
	type EditorCollaborationState,
} from 'ooxml-ui/bindings/collaboration';
import { angularDefaults } from 'ooxml-ui/bindings/defaults';

const angular = { signal, effect, untracked, inject, DestroyRef };
const defaults = angularDefaults({ InjectionToken, inject, computed });

/**
 * Theme, colours and locale for every Office component below, whatever its product:
 * `providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))]` in
 * `bootstrapApplication`, a route or a component. A function is followed live, so it may read
 * signals. Nested ones merge, and an input set on a component wins.
 */
export const provideOfficeDefaults = defaults.provideOfficeDefaults;
/** The defaults in effect here as a signal; empty without a provider. Needs an injection context. */
export const injectOfficeDefaults = defaults.injectOfficeDefaults;

/**
 * Collaboration of the editor a `viewChild` signal holds (`WordEditorComponent` or
 * `WordEditorSignalsComponent`); call it in an injection context such as a field initialiser:
 * `sharing = injectWordCollaboration(this.editor)`. `state` is a signal (`status`, `peers`, `owner`,
 * `error`...) beside `join({ roomId })`, `leave()` and `reconnect()`. The `collaboration` input wins
 * over `join`. A recreated editor joins its room again; destroying the caller does not leave it.
 */
export function injectWordCollaboration(editor: () => unknown) {
	const bound = injectEditorCollaboration<DocxCollaborationOptions>(angular, editor);
	return { ...bound, state: bound.state as Signal<EditorCollaborationState> };
}

/**
 * Bring your own assistant, for the editor a `viewChild` signal holds; call it in an injection
 * context. Hand `describe()` to your model and its tool calls to `call()`, and show
 * `state().pending` for a person to `approve` or `reject`. The document is unchanged until then.
 * An approved edit loads the changed document, so the undo history is lost; an editor in a live
 * room refuses edits. `options` may read signals. Destroying the caller rejects what is pending.
 */
export function injectWordAssistant(editor: () => unknown, options?: () => EditorAssistantOptions) {
	// Assigned, not spread: `bridge` is a getter, which a copy would freeze.
	const bound = injectEditorAssistant(angular, 'docx', editor, options);
	return Object.assign(bound, { state: bound.state as Signal<AssistantState> });
}
