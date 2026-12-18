// `ooxml-ui/bindings/collaboration/solid`.
import type { Accessor } from 'solid-js';
import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { createFollow } from '../follow/solid';
import {
	createEditorCollaboration as createController,
	type EditorCollaboration,
	type EditorCollaborationState,
} from './controller';

/**
 * Collaboration of the editor whose handle `target()` holds: a `state` accessor with `join`,
 * `leave` and `reconnect`. Disposing the calling component does not leave the room.
 */
export function createEditorCollaboration<O extends object = CollaborationOptions>(
	target: Accessor<unknown>,
): Pick<EditorCollaboration<O>, 'join' | 'leave' | 'reconnect'> & {
	readonly state: Accessor<EditorCollaborationState>;
} {
	const controller = createController<O>();
	const { join, leave, reconnect } = controller;
	return { state: createFollow(controller, target), join, leave, reconnect };
}
