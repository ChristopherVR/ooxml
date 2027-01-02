import { createProgressiveDeckController, motionPathPresetById, pendingSlide } from 'ooxml-ui/pptx';
// oxlint-disable react-hooks/rules-of-hooks
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { computed, ref } from 'vue';

import { useSlideMutations } from './useSlideMutations';

const SHAPE = { type: 'shape', id: 'sp1', x: 0, y: 0, width: 100, height: 40 } as PptxElement;

function setup(onNotesChanged?: (notes: string) => void) {
	const slides = ref<PptxSlide[]>([{ id: 's1', elements: [SHAPE] } as unknown as PptxSlide]);
	const activeSlideIndex = ref(0);
	const pushHistory = vi.fn();
	const mutations = useSlideMutations({
		slides,
		activeSlideIndex,
		activeSlide: computed(() => slides.value[activeSlideIndex.value]),
		pushHistory,
		selectedElements: computed(() => [SHAPE]),
		...(onNotesChanged ? { onNotesChanged } : {}),
	});
	return { slides, mutations, pushHistory };
}

/**
 * The `motionPath` bucket carries a catalogue id whose path GEOMETRY is what
 * gets stored, so it must not be cast into the preset field the other three
 * buckets write. That mix-up is invisible until save time, where it emits a
 * preset name no renderer knows.
 */
describe('useSlideMutations onNotesUpdate', () => {
	it('reports the new notes text to the host after the edit lands', () => {
		const onNotesChanged = vi.fn();
		const { slides, mutations } = setup(onNotesChanged);

		mutations.onNotesUpdate('Say hello');

		expect(slides.value[0].notes).toBe('Say hello');
		expect(onNotesChanged).toHaveBeenCalledExactlyOnceWith('Say hello');
	});
});

describe('useSlideMutations onAddAnimation', () => {
	it('stores a motion path as geometry, not as a preset name', () => {
		const { slides, mutations, pushHistory } = setup();

		mutations.onAddAnimation('lineRight', 'motionPath');

		const animation = slides.value[0].animations?.[0];
		expect(animation).toMatchObject({
			elementId: 'sp1',
			motionPath: motionPathPresetById('lineRight')?.path,
			motionPathEditMode: 'relative',
		});
		expect(animation?.entrance).toBeUndefined();
		expect(pushHistory).toHaveBeenCalledOnce();
	});

	it('still routes the three preset buckets to their own fields', () => {
		const { slides, mutations } = setup();

		mutations.onAddAnimation('fadeIn', 'entrance');

		expect(slides.value[0].animations?.[0]).toMatchObject({ elementId: 'sp1', entrance: 'fadeIn' });
		expect(slides.value[0].animations?.[0].motionPath).toBeUndefined();
	});

	it('keeps a path and a preset on the same timeline entry', () => {
		const { slides, mutations } = setup();

		mutations.onAddAnimation('fadeIn', 'entrance');
		mutations.onAddAnimation('arcUp', 'motionPath');

		expect(slides.value[0].animations).toHaveLength(1);
		expect(slides.value[0].animations?.[0]).toMatchObject({
			entrance: 'fadeIn',
			motionPath: motionPathPresetById('arcUp')?.path,
		});
	});

	it('leaves the list untouched for an unknown catalogue id', () => {
		const { slides, mutations } = setup();

		mutations.onAddAnimation('notAPath', 'motionPath');

		expect(slides.value[0].animations).toStrictEqual([]);
	});
});

describe('useSlideMutations onNotesUpdate', () => {
	it('stores the text with its rich segments so formatting survives', () => {
		const { slides, mutations, pushHistory } = setup();
		const segments = [{ text: 'Bold', style: { bold: true } }];

		mutations.onNotesUpdate('Bold', segments);

		expect(slides.value[0]).toMatchObject({ notes: 'Bold', notesSegments: segments });
		expect(pushHistory).toHaveBeenCalledOnce();
	});

	it('writes to the slide with the given id, and to none when that slide is gone', () => {
		const { slides, mutations, pushHistory } = setup();
		const own = slides.value[0];
		slides.value = [{ ...own, id: 'new' }, own];

		mutations.onNotesUpdate('Typed', undefined, own.id);
		mutations.onNotesUpdate('Lost', undefined, 'deleted');

		expect(slides.value[1].notes).toBe('Typed');
		expect(slides.value[0].notes).toBe(own.notes);
		expect(pushHistory).toHaveBeenCalledOnce();
	});

	it('drops stale segments when the notes are cleared or plain', () => {
		const { slides, mutations } = setup();
		mutations.onNotesUpdate('Bold', [{ text: 'Bold', style: { bold: true } }]);

		mutations.onNotesUpdate('', []);

		expect(slides.value[0].notes).toBe('');
		expect(slides.value[0].notesSegments).toBeUndefined();
	});

	it('leaves segments alone for a text-only update', () => {
		const { slides, mutations } = setup();
		mutations.onNotesUpdate('Bold', [{ text: 'Bold', style: { bold: true } }]);

		mutations.onNotesUpdate('Other');

		expect(slides.value[0]).toMatchObject({ notes: 'Other' });
		expect(slides.value[0].notesSegments).toHaveLength(1);
	});
});

describe('useSlideMutations applySlideBackgroundPatch', () => {
	it('drops the loaded picture path when the background picture is removed', () => {
		const { slides, mutations } = setup();
		slides.value = [
			{
				...slides.value[0],
				backgroundImage: 'blob:loaded',
				backgroundImagePath: 'ppt/media/image1.png',
			} as PptxSlide,
		];

		mutations.applySlideBackgroundPatch({ backgroundImage: undefined });

		expect(slides.value[0]).not.toHaveProperty('backgroundImagePath');
		expect(slides.value[0].backgroundImage).toBeUndefined();
	});
});

describe('useSlideMutations onApplyTransitionToAll', () => {
	it('waits for the rest of the deck, then changes every slide as one undo step', async () => {
		const controller = createProgressiveDeckController(2);
		const first = { id: 's1', elements: [], transition: { type: 'fade' } } as unknown as PptxSlide;
		const slides = ref<PptxSlide[]>([first, pendingSlide(1)]);
		const pushHistory = vi.fn();
		const canEdit = ref(true);
		const mutations = useSlideMutations({
			slides,
			activeSlideIndex: ref(0),
			activeSlide: computed(() => slides.value[0]),
			pushHistory,
			selectedElements: computed(() => []),
			progressiveDeck: () => controller,
			canEdit: () => canEdit.value,
			applyToAllLabel: () => 'Apply To All',
		});
		mutations.onApplyTransitionToAll();
		expect(pushHistory).not.toHaveBeenCalled();
		await Promise.resolve();
		expect(controller.getSnapshot().asked).toStrictEqual(['Apply To All']);
		slides.value = [first, { id: 's2', elements: [] } as unknown as PptxSlide];
		controller.finish();
		await vi.waitFor(() => expect(controller.isWaiting()).toBe(false));
		expect(slides.value.map((slide) => slide.transition?.type)).toStrictEqual(['fade', 'fade']);
		expect(pushHistory).toHaveBeenCalledOnce();

		canEdit.value = false;
		mutations.onApplyTransitionToAll();
		expect(pushHistory).toHaveBeenCalledOnce();
	});

	it('says that it did not run when the deck has become read-only', async () => {
		const controller = createProgressiveDeckController(1);
		const first = { id: 's1', elements: [], transition: { type: 'fade' } } as unknown as PptxSlide;
		const slides = ref<PptxSlide[]>([first]);
		const pushHistory = vi.fn();
		const canEdit = ref(true);
		const mutations = useSlideMutations({
			slides,
			activeSlideIndex: ref(0),
			activeSlide: computed(() => slides.value[0]),
			pushHistory,
			selectedElements: computed(() => []),
			progressiveDeck: () => controller,
			canEdit: () => canEdit.value,
			applyToAllLabel: () => 'Apply To All',
		});
		mutations.onApplyTransitionToAll();
		canEdit.value = false;
		controller.finish();
		await vi.waitFor(() => expect(controller.isWaiting()).toBe(false));
		expect(pushHistory).not.toHaveBeenCalled();
		expect(controller.getSnapshot().missed).toStrictEqual(['Apply To All']);
	});
});
