import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import { describe, expect, it, vi } from 'vitest';
import { ref } from 'vue';

import { useElementClipboard } from './useElementClipboard';

/** An open file that names the elements it takes over. */
function file(name: string): PptxHandler {
	const source = {};
	return {
		copySource: () => source,
		ownsCopySource: (other: unknown) => other === source,
		adoptElements: vi.fn(async (elements: PptxElement[]) => ({
			elements: elements.map((element) => ({ ...element, name })),
			leftOut: ['part'],
		})),
	} as unknown as PptxHandler;
}

function shape(id: string, x = 0, y = 0): PptxElement {
	return { type: 'shape', id, name: '', x, y, width: 100, height: 50 } as PptxElement;
}

function group(id: string, children: PptxElement[]): PptxElement {
	return {
		type: 'group',
		id,
		name: '',
		x: 0,
		y: 0,
		width: 100,
		height: 50,
		children,
	} as PptxElement;
}

function useHarness() {
	const elements = new Map<string, PptxElement>();
	const selectedElementIds = ref<string[]>([]);
	const clipboard = useElementClipboard({
		findSlideElement: (id) => elements.get(id),
		addElement: (el) => elements.set(el.id, el),
		removeElement: (id) => elements.delete(id),
		selectedElementIds,
	});
	return { elements, selectedElementIds, clipboard };
}

describe('useElementClipboard', () => {
	it('pastes with the shared 20px cascade offset', () => {
		const { elements, clipboard } = useHarness();
		elements.set('a', shape('a', 0, 0));
		clipboard.copyElement('a');
		clipboard.pasteElement();
		const pasted = [...elements.values()].find((el) => el.id !== 'a')!;
		expect(pasted.id).not.toBe('a');
		expect(pasted.x).toBe(20);
		expect(pasted.y).toBe(20);
	});

	it('re-ids every descendant of a pasted group, not just the root', () => {
		const { elements, clipboard } = useHarness();
		elements.set('g', group('g', [shape('child-1'), shape('child-2')]));
		clipboard.copyElement('g');
		clipboard.pasteElement();
		const pasted = [...elements.values()].find((el) => el.id !== 'g') as PptxElement & {
			children: PptxElement[];
		};
		expect(pasted.id).not.toBe('g');
		const childIds = pasted.children.map((c) => c.id);
		expect(childIds).not.toContain('child-1');
		expect(childIds).not.toContain('child-2');
		expect(new Set(childIds).size).toBe(2);
	});

	it('pastes a copy from another file as part of the open one, with a notice', async () => {
		const elements = new Map([['a', shape('a')]]);
		const [first, second] = [file('first'), file('second')];
		let open = first;
		const notify = vi.fn();
		const elsewhere = vi.fn();
		let shown: string | undefined = 's1';
		const clipboard = useElementClipboard({
			findSlideElement: (id) => elements.get(id),
			addElement: (element) => elements.set(element.id, element),
			removeElement: (id) => elements.delete(id),
			selectedElementIds: ref<string[]>([]),
			getHandler: () => open,
			notify,
			getSlides: () => ['s1', 's2'].map((id) => ({ id, elements: [] }) as unknown as PptxSlide),
			getPasteTarget: () => (shown === undefined ? undefined : { slideId: shown }),
			addElementElsewhere: elsewhere,
		});
		clipboard.copyElement('a');
		open = second;
		expect(clipboard.pasteElement()).toBeUndefined();
		await vi.waitFor(() => expect(elements.size).toBe(2));
		expect(clipboard.pasteElement()).toMatchObject({ name: 'second' });
		expect([...elements.values()].map(({ name }) => name)).toEqual(['', 'second', 'second']);
		expect(second.adoptElements).toHaveBeenCalledOnce();
		expect(notify).toHaveBeenCalledOnce();

		// Another slide is shown when the paste ends: it still goes to its own, as a clone.
		open = file('third');
		clipboard.pasteElement();
		shown = 's2';
		await vi.waitFor(() => expect(elsewhere).toHaveBeenCalledOnce());
		expect(elsewhere).toHaveBeenCalledWith('s1', expect.objectContaining({ name: 'third' }));

		// The file can no longer be edited then: nothing is inserted, and a notice says so.
		open = file('fourth');
		clipboard.pasteElement();
		shown = undefined;
		await vi.waitFor(() =>
			expect(notify.mock.lastCall).toMatchObject([{ messageKey: 'pptx.paste.stopped' }]),
		);
		expect(elements.size).toBe(3);
		expect(elsewhere).toHaveBeenCalledOnce();
	});
});
