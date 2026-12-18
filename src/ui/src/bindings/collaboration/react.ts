// `ooxml-ui/bindings/collaboration/react`.
import { useMemo } from 'react';
import type { CollaborationOptions } from 'ooxml-core/collab/light';
import { useFollow, type ReactFollowTarget } from '../follow/react';
import {
	createEditorCollaboration,
	type EditorCollaboration,
	type EditorCollaborationState,
} from './controller';

/**
 * Collaboration of the editor behind `ref`: the state with `join`, `leave` and `reconnect`, which
 * keep their identity. Unmounting the calling component does not leave the room.
 */
export function useEditorCollaboration<O extends object = CollaborationOptions>(
	ref: ReactFollowTarget,
): EditorCollaborationState & Pick<EditorCollaboration<O>, 'join' | 'leave' | 'reconnect'> {
	const { controller, state } = useFollow<EditorCollaborationState, EditorCollaboration<O>>(
		createEditorCollaboration<O>,
		ref,
	);
	return useMemo(() => {
		const { join, leave, reconnect } = controller;
		return { ...state, join, leave, reconnect };
	}, [controller, state]);
}
