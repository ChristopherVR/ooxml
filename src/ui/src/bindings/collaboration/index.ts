// `ooxml-ui/bindings/collaboration`: collaboration for a host's own UI, framework-neutral. The hooks
// are the `/react`, `/vue` and `/solid` subpaths; Angular products use `injectEditorCollaboration`,
// Svelte and plain JavaScript the controller (a store: `readableState(controller)`).
import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { injectFollow, type AngularFollow } from '../follow/angular';
import {
	createEditorCollaboration,
	type EditorCollaboration,
	type EditorCollaborationState,
} from './controller';

export {
	COLLABORATION_PROP_MESSAGE,
	createEditorCollaboration,
	type CollaborationOwner,
	type EditorCollaboration,
	type EditorCollaborationState,
} from './controller';
export { teamsCollaboration, type TeamsCollaborationState } from './teams';
export type { FollowController } from '../follow/index';
export type { AngularFollow } from '../follow/angular';

/** The commands every framework's hook returns beside the state. */
export type CollaborationCommands<O extends object = CollaborationOptions> = Pick<
	EditorCollaboration<O>,
	'join' | 'leave' | 'reconnect'
>;

/**
 * Angular: collaboration of the editor a `viewChild` signal holds, as a `state` signal with the
 * commands. Pass Angular's own functions (`{ signal, effect, untracked, inject, DestroyRef }`) and
 * call it in an injection context.
 */
export function injectEditorCollaboration<O extends object = CollaborationOptions>(
	angular: AngularFollow,
	target: () => unknown,
): CollaborationCommands<O> & { readonly state: () => EditorCollaborationState } {
	const controller = createEditorCollaboration<O>();
	const { join, leave, reconnect } = controller;
	return { state: injectFollow(angular, controller, target), join, leave, reconnect };
}
