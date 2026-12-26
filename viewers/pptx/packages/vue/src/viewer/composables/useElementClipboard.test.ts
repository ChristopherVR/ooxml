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
			tableStyles: { [name]: { styleId: name } },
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
	const removeElements = vi.fn((ids: readonly string[]) =>
		ids.forEach((id) => elements.delete(id)),
	);
	const clipboard = useElementClipboard({
		getSlideElements: () => [...elements.values()],
		addElements: (added) => added.forEach((el) => elements.set(el.id, el)),
		removeElements,
		selectedElementIds,
	});
	return { elements, selectedElementIds, clipboard, removeElements };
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

	it('copies the whole selection, a connector joined to the copied shapes', () => {
		const { elements, selectedElementIds, clipboard } = useHarness();
		const line = {
			...shape('line'),
			type: 'connector',
			shapeStyle: {
				connectorStartConnection: { shapeId: 'a', connectionSiteIndex: 3 },
				connectorEndConnection: { shapeId: 'b', connectionSiteIndex: 1 },
			},
		} as unknown as PptxElement;
		for (const element of [shape('a'), shape('b'), line]) elements.set(element.id, element);
		selectedElementIds.value = ['line', 'b', 'a'];
		clipboard.copyElement('b');
		const done = vi.fn();
		clipboard.pasteElement(done);
		const [a, b, copy] = [...elements.values()].slice(3);
		expect(copy).toMatchObject({
			type: 'connector',
			shapeStyle: {
				connectorStartConnection: { shapeId: a.id },
				connectorEndConnection: { shapeId: b.id },
			},
		});
		expect(done).toHaveBeenCalledExactlyOnceWith(
			[a, b, copy].map(({ id }) => expect.objectContaining({ id })),
		);
	});

	it('cuts the selection, or only the object that is not part of it', () => {
		const { elements, selectedElementIds, clipboard, removeElements } = useHarness();
		for (const id of ['a', 'b', 'c']) elements.set(id, shape(id));
		selectedElementIds.value = ['a', 'b'];
		clipboard.cutElement('c');
		expect(clipboard.clipboard.value?.elements.map(({ id }) => id)).toEqual(['c']);
		clipboard.cutElement('b');
		expect(clipboard.clipboard.value?.elements.map(({ id }) => id)).toEqual(['a', 'b']);
		expect(removeElements.mock.calls).toEqual([[['c']], [['a', 'b']]]);
	});

	it('pastes a copy from another file as part of the open one, with a notice', async () => {
		const elements = new Map([['a', shape('a')]]);
		const [first, second] = [file('first'), file('second')];
		let open = first;
		const notify = vi.fn();
		const elsewhere = vi.fn();
		const setTableStyles = vi.fn();
		let shown: string | undefined = 's1';
		const clipboard = useElementClipboard({
			getSlideElements: () => [...elements.values()],
			addElements: (added) => added.forEach((element) => elements.set(element.id, element)),
			removeElements: vi.fn(),
			selectedElementIds: ref<string[]>([]),
			getHandler: () => open,
			notify,
			setTableStyles,
			getSlides: () => ['s1', 's2'].map((id) => ({ id, elements: [] }) as unknown as PptxSlide),
			getPasteTarget: () => (shown === undefined ? undefined : { slideId: shown }),
			addElementsElsewhere: elsewhere,
		});
		clipboard.copyElement('a');
		open = second;
		const done = vi.fn();
		clipboard.pasteElement(done);
		expect(done).not.toHaveBeenCalled();
		await vi.waitFor(() => expect(elements.size).toBe(2));
		clipboard.pasteElement(done);
		expect(done).toHaveBeenCalledTimes(2);
		expect([...elements.values()].map(({ name }) => name)).toEqual(['', 'second', 'second']);
		expect(second.adoptElements).toHaveBeenCalledOnce();
		expect(setTableStyles).toHaveBeenCalledExactlyOnceWith({ second: { styleId: 'second' } });
		expect(notify).toHaveBeenCalledOnce();

		// Another slide is shown when the paste ends: it still goes to its own, as a clone.
		open = file('third');
		clipboard.pasteElement();
		shown = 's2';
		await vi.waitFor(() => expect(elsewhere).toHaveBeenCalledOnce());
		expect(elsewhere).toHaveBeenCalledWith('s1', [expect.objectContaining({ name: 'third' })]);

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

/** A clipboard that takes every format. */
function stubClipboardTypes(): string[][] {
	const written: string[][] = [];
	class Item {
		static supports = () => true;
		constructor(data: Record<string, unknown>) {
			written.push(Object.keys(data));
		}
	}
	vi.stubGlobal('ClipboardItem', Item);
	vi.stubGlobal('navigator', { clipboard: { write: async () => undefined } });
	return written;
}
const BETWEEN_WINDOWS = 'web application/x-pptx-viewer-elements+json';

it('copies to other windows while the host allows it, and pastes what came from one', () => {
	const written = stubClipboardTypes();
	try {
		const handler = file('first');
		let isAllowed = true;
		const added: PptxElement[] = [];
		const clipboard = useElementClipboard({
			getSlideElements: () => [{ ...shape('a'), text: 'Alpha' } as PptxElement],
			addElements: (elements) => void added.push(...elements),
			removeElements: vi.fn(),
			selectedElementIds: ref<string[]>([]),
			getHandler: () => handler,
			isBetweenWindows: () => isAllowed,
		});
		clipboard.copyElement('a');
		expect(written.at(-1)).toContain(BETWEEN_WINDOWS);
		isAllowed = false;
		clipboard.copyElement('a');
		expect(written.at(-1)).not.toContain(BETWEEN_WINDOWS);

		const received = [{ ...shape('b'), text: 'Beta' } as PptxElement];
		clipboard.receive(received);
		expect(clipboard.clipboard.value?.elements[0]).toBe(received[0]);
		clipboard.pasteElement();
		expect(added).toMatchObject([{ text: 'Beta' }]);
	} finally {
		vi.unstubAllGlobals();
	}
});
