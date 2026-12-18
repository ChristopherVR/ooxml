// The Angular half of the binding features: the kit imports no Angular, so this hands it the
// functions of the host's own copy.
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
import {
	injectEditorAssistant,
	type AssistantState,
	type EditorAssistantOptions,
} from 'ooxml-ui/bindings/assistant';
import {
	injectEditorCollaboration,
	type EditorCollaborationState,
} from 'ooxml-ui/bindings/collaboration';
import {
	angularDefaults,
	type DefaultsSource,
	type OfficeDefaults,
} from 'ooxml-ui/bindings/defaults';
import type { VisioCollaborationOptions } from 'ooxml-ui/visio';

const angular = { signal, effect, untracked, inject, DestroyRef };
const defaults = angularDefaults({ InjectionToken, inject, computed });

/**
 * Theme, colours and locale for every Office component below (Word, Excel and Visio alike): put it
 * in the `providers` of `bootstrapApplication`, a route or a component. Pass a function that reads
 * signals to change them live. A nested provider inherits what it leaves out, and an input bound
 * on a component wins.
 */
export const provideOfficeDefaults = (source: DefaultsSource) =>
	defaults.provideOfficeDefaults(source);

/** The defaults in effect here as a signal; empty without a provider. Needs an injection context. */
export const injectOfficeDefaults = (): Signal<OfficeDefaults> =>
	defaults.injectOfficeDefaults() as Signal<OfficeDefaults>;

/**
 * Collaboration of a viewer held by a `viewChild` signal, for a host's own Share button and people
 * list: a `state` signal with `join`, `leave` and `reconnect`. Call it in an injection context (a
 * field initialiser). The `collaboration` input wins over `join`, a remounted viewer joins its room
 * again, and destroying the calling component does not leave the room.
 *
 * ```ts
 * readonly viewer = viewChild(VisioViewerComponent);
 * readonly sharing = injectVisioCollaboration(this.viewer);
 * ```
 */
export function injectVisioCollaboration(viewer: () => unknown) {
	const bound = injectEditorCollaboration<VisioCollaborationOptions>(angular, viewer);
	return { ...bound, state: bound.state as Signal<EditorCollaborationState> };
}

/**
 * Bring your own assistant for a viewer held by a `viewChild` signal: a `state` signal (`pending`,
 * `mode`...) with `describe`, `call`, `approve` and `reject`. Each edit waits in `pending` until a
 * person decides. Call it in an injection context; `options` may read signals. Destroying the
 * calling component rejects what is pending.
 */
export function injectVisioAssistant(
	viewer: () => unknown,
	options?: () => EditorAssistantOptions,
) {
	const bound = injectEditorAssistant(angular, 'visio', viewer, options);
	// Not a copy: `bridge` is a getter that follows the options.
	return Object.assign(bound, { state: bound.state as Signal<AssistantState> });
}
