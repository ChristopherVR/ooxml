/**
 * `useBroadcastFollow`: a broadcast's viewer follows the presenter (the session
 * `owner`) each time the presenter's slide changes, through the shared
 * `createBroadcastFollower` every binding uses. Between moves the viewer may
 * look back at another slide without being pulled back; a `collaborator` is
 * never moved; following a peer by hand stands it down; and the deck arriving
 * after the presenter's presence still lands the viewer on the presenter's
 * slide.
 *
 * @module composables/useBroadcastFollow
 */
import { createBroadcastFollower } from 'ooxml-ui/pptx';
import type { CollaborationRole } from 'ooxml-ui/pptx';
import { watch } from 'vue';
import type { Ref } from 'vue';

export interface BroadcastFollowSources {
	remotePresences: Ref<readonly { role?: CollaborationRole | undefined; activeSlide: number }[]>;
	activeRole: Ref<CollaborationRole | undefined>;
	followedClientId: Ref<number | null>;
	slideCount: () => number;
	activeSlideIndex: Ref<number>;
	goTo: (index: number) => void;
}

export function useBroadcastFollow(sources: BroadcastFollowSources): void {
	const follower = createBroadcastFollower();
	watch(
		[sources.remotePresences, sources.activeRole, sources.followedClientId, sources.slideCount],
		() => {
			const target = follower.step({
				localRole: sources.activeRole.value,
				peers: sources.remotePresences.value.map((peer) => ({
					role: peer.role,
					activeSlideIndex: peer.activeSlide,
				})),
				slideCount: sources.slideCount(),
				followingPeer: sources.followedClientId.value !== null,
				currentSlide: sources.activeSlideIndex.value,
			});
			if (target !== null) {
				sources.goTo(target);
			}
		},
		{ immediate: true },
	);
}
