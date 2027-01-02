import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';
import { computed, effectScope, ref, shallowRef } from 'vue';

import type { UseCollaborationOptions } from './collaboration-types';
import { useCollaborationWiring } from './useCollaborationWiring';

let options: UseCollaborationOptions | undefined;

vi.mock('./useCollaboration', () => ({
	useCollaboration: (given: UseCollaborationOptions) => {
		options = given;
		return { active: ref(false), activeCollaboration: ref(null), followedSlideIndex: ref(null) };
	},
}));
vi.mock('./useBroadcastFollow', () => ({ useBroadcastFollow: () => {} }));

it('reads the pictures of a layout that somebody gave a slide', async () => {
	const artwork = [{ id: 'layout-pic', type: 'picture' }] as unknown as PptxElement[];
	const slides = shallowRef<PptxSlide[]>([]);
	const kept = shallowRef<Record<string, PptxElement[]>>({});
	const followSlideLayout = vi.fn().mockResolvedValue(artwork);
	// One object for one open file, as in the viewer: another one stands for another file.
	const handler = { slideLayoutPath: () => undefined, followSlideLayout };
	const scope = effectScope();
	scope.run(() =>
		useCollaborationWiring({
			slides,
			getTemplateElements: () => kept.value,
			setTemplateElements: (map: Record<string, PptxElement[]>) => {
				kept.value = map;
			},
			getHandler: () => handler,
			getSourceBytes: () => null,
			selectedElementIds: ref([]),
			activeSlideIndex: ref(0),
			effectiveZoom: computed(() => 1),
			authorName: () => 'A',
			goTo: () => {},
			onStartCollaboration: () => {},
			onStopCollaboration: () => {},
		} as unknown as Parameters<typeof useCollaborationWiring>[0]),
	);
	const added = { id: 's2', elements: [], layoutPath: 'two' } as unknown as PptxSlide;
	options!.onRemoteSlides([added]);
	await vi.waitFor(() => expect(kept.value).toStrictEqual({ s2: artwork }));
	expect(followSlideLayout.mock.calls).toStrictEqual([['s2', 'two']]);
	// The layout came from the room: the slide has its path in this page's file from now on.
	const arrived = [{ id: 'layout-arrived', type: 'picture' }] as unknown as PptxElement[];
	followSlideLayout.mockResolvedValue(arrived);
	options!.onRemoteSlides([{ ...added, layoutPath: 'here' }]);
	await vi.waitFor(() => expect(kept.value).toStrictEqual({ s2: arrived }));
	scope.stop();
});
