// `ooxml-ui/bindings/collaboration/vue`.
import type { MaybeRefOrGetter, ShallowRef } from 'vue';
import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { useFollow } from '../follow/vue';
import {
	createEditorCollaboration,
	type EditorCollaboration,
	type EditorCollaborationState,
} from './controller';

/**
 * Collaboration of the editor behind a template ref: a readonly `state` ref with `join`, `leave`
 * and `reconnect`. Unmounting the calling component does not leave the room.
 */
export function useEditorCollaboration<O extends object = CollaborationOptions>(
	target: MaybeRefOrGetter<unknown>,
): Pick<EditorCollaboration<O>, 'join' | 'leave' | 'reconnect'> & {
	readonly state: Readonly<ShallowRef<EditorCollaborationState>>;
} {
	const controller = createEditorCollaboration<O>();
	const { join, leave, reconnect } = controller;
	return { state: useFollow(controller, target), join, leave, reconnect };
}
