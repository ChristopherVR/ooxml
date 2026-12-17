/**
 * A broadcast's viewer follows each move of the presenter, may look back at
 * another slide in between, and is never pulled back for anything else. Vue
 * used to watch only the presenter's slide, so the deck arriving after the
 * presenter's presence left a viewer on slide 1, and stopping a by-hand follow
 * never rejoined the presenter.
 */
import type { CollaborationRole } from 'ooxml-ui/pptx';
import { describe, expect, it } from 'vitest';
import { nextTick, ref } from 'vue';

import { useBroadcastFollow } from './useBroadcastFollow';

function audience(role: CollaborationRole, slideCount = 5) {
	const remotePresences = ref<{ role?: CollaborationRole; activeSlide: number }[]>([]);
	const activeRole = ref<CollaborationRole | undefined>(role);
	const followedClientId = ref<number | null>(null);
	const count = ref(slideCount);
	const activeSlideIndex = ref(0);
	useBroadcastFollow({
		remotePresences,
		activeRole,
		followedClientId,
		slideCount: () => count.value,
		activeSlideIndex,
		goTo: (index) => {
			activeSlideIndex.value = index;
		},
	});
	const presenterOn = async (slide: number) => {
		remotePresences.value = [
			{ role: 'collaborator', activeSlide: 4 },
			{ role: 'owner', activeSlide: slide },
		];
		await nextTick();
	};
	return { activeSlideIndex, followedClientId, count, presenterOn };
}

describe('useBroadcastFollow', () => {
	it('follows each move and lets the viewer look back in between', async () => {
		const a = audience('viewer');
		await a.presenterOn(2);
		expect(a.activeSlideIndex.value).toBe(2);
		a.activeSlideIndex.value = 0;
		await a.presenterOn(2);
		expect(a.activeSlideIndex.value).toBe(0);
		await a.presenterOn(3);
		expect(a.activeSlideIndex.value).toBe(3);
	});

	it('lands on the presenter slide once the deck arrives', async () => {
		const a = audience('viewer', 1);
		await a.presenterOn(3);
		expect(a.activeSlideIndex.value).toBe(0);
		a.count.value = 5;
		await nextTick();
		expect(a.activeSlideIndex.value).toBe(3);
	});

	it('stands down while following a peer by hand and rejoins on Stop', async () => {
		const a = audience('viewer');
		await a.presenterOn(1);
		a.followedClientId.value = 9;
		await a.presenterOn(2);
		expect(a.activeSlideIndex.value).toBe(1);
		a.followedClientId.value = null;
		await nextTick();
		expect(a.activeSlideIndex.value).toBe(2);
	});

	it('leaves a collaborator free', async () => {
		const a = audience('collaborator');
		await a.presenterOn(3);
		expect(a.activeSlideIndex.value).toBe(0);
	});
});
