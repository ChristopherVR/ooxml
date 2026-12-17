/**
 * useBroadcastFollower: Automatically follows the broadcaster's active
 * slide when the local user has the `viewer` role.
 *
 * Detects the remote user with `role === 'owner'` (the broadcaster is the
 * session owner) and moves the local `activeSlideIndex` to their slide each
 * time it changes, through the shared `createBroadcastFollower`. Between moves
 * the viewer may look at another slide; following a peer by hand (`paused`)
 * stands it down.
 *
 * @module collaboration/useBroadcastFollower
 */
import { createBroadcastFollower } from 'ooxml-ui/pptx';
import { useEffect, useRef } from 'react';

import type { CollaborationContextValue } from './types';

// ---------------------------------------------------------------------------
// Input
// ---------------------------------------------------------------------------

export interface UseBroadcastFollowerInput {
	/** The collaboration context (null when collaboration is disabled). */
	collab: CollaborationContextValue | null;
	/** Current local active slide index. */
	activeSlideIndex: number;
	/** Setter for the active slide index. */
	setActiveSlideIndex: (index: number) => void;
	/** Total number of slides (for bounds checking). */
	slideCount: number;
	/**
	 * When true, auto-follow stands down (e.g. the local user is manually
	 * following a specific peer via the follow bar). Defaults to false.
	 */
	paused?: boolean;
}

// ---------------------------------------------------------------------------
// Hook
// ---------------------------------------------------------------------------

export function useBroadcastFollower({
	collab,
	activeSlideIndex,
	setActiveSlideIndex,
	slideCount,
	paused = false,
}: UseBroadcastFollowerInput): void {
	// One shared follower per viewer: it moves the audience only when the
	// presenter's slide CHANGES, so a viewer who looks back at another slide is
	// not pulled back until the presenter moves on (the same rule in all five
	// bindings).
	const follower = useRef<BroadcastFollower | null>(null);
	follower.current ??= createBroadcastFollower();

	useEffect(() => {
		if (!collab) {
			return;
		}
		const target = follower.current?.step({
			localRole: collab.config.role,
			peers: collab.remoteUsers,
			slideCount,
			followingPeer: paused,
			currentSlide: activeSlideIndex,
		});
		if (target !== null && target !== undefined) {
			setActiveSlideIndex(target);
		}
	}, [collab, activeSlideIndex, setActiveSlideIndex, slideCount, paused]);
}

type BroadcastFollower = ReturnType<typeof createBroadcastFollower>;
