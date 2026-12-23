import type { ElementCopySource, PptxElement } from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import {
	noteCopySource,
	pasteCopiedElements,
	pasteLeftOutToast,
	type CopiedElementsHost,
	type CopyDeck,
} from './element-copy-source';

const shape = (id: string): PptxElement =>
	({ id, type: 'shape', x: 0, y: 0, width: 10, height: 10 }) as PptxElement;

/** A deck that takes elements over by renaming them. */
function deck(name: string, leftOut: 'part'[] = []) {
	const source = { name } as unknown as ElementCopySource;
	return {
		source,
		copySource: () => source,
		ownsCopySource: (other: ElementCopySource) => other === source,
		adoptElements: vi.fn(async (elements: readonly PptxElement[]) => ({
			elements: elements.map((element) => ({ ...element, name })),
			leftOut,
		})),
	};
}

function viewer(open: CopyDeck | null) {
	const state = { open, clipboard: [] as readonly PptxElement[] };
	const pasted: (string | undefined)[] = [];
	const notify = vi.fn();
	const host: CopiedElementsHost = {
		elements: () => state.clipboard,
		deck: () => state.open,
		replace: (elements) => (state.clipboard = elements),
		notify,
		paste: (elements) => pasted.push(...elements.map(({ name }) => name)),
	};
	const copy = (from: CopyDeck | null, ...elements: PptxElement[]): void => {
		state.clipboard = elements;
		noteCopySource(elements, from);
	};
	return { state, pasted, notify, host, copy, paste: () => pasteCopiedElements(host) };
}

describe('pasteCopiedElements', () => {
	it('pastes at once in the deck of the copy, and what has no deck', () => {
		const one = deck('one');
		const { copy, paste, pasted, state } = viewer(one);
		copy(one, shape('a'));
		void paste();
		expect(pasted).toHaveLength(1);
		copy(null, shape('b'));
		state.open = null;
		void paste();
		expect(pasted).toHaveLength(2);
		expect(one.adoptElements).not.toHaveBeenCalled();
	});

	it('does nothing with an empty clipboard', async () => {
		const { paste, pasted } = viewer(deck('one'));
		await paste();
		expect(pasted).toHaveLength(0);
	});

	it('takes the elements into another deck once, and says once what was left out', async () => {
		const [one, two] = [deck('one'), deck('two', ['part'])];
		const { copy, paste, pasted, notify } = viewer(two);
		const element = shape('a');
		copy(one, element);
		await Promise.all([paste(), paste()]);
		await paste();
		expect(pasted).toStrictEqual(['two', 'two', 'two']);
		expect(two.adoptElements).toHaveBeenCalledExactlyOnceWith([element], one.source);
		expect(notify).toHaveBeenCalledExactlyOnceWith(pasteLeftOutToast(['part']));
	});

	it('takes them on into a third deck', async () => {
		const [one, two, three] = [deck('one'), deck('two'), deck('three')];
		const { copy, paste, pasted, state } = viewer(two);
		copy(one, shape('a'));
		await paste();
		state.open = three;
		await paste();
		expect(pasted).toStrictEqual(['two', 'three']);
		expect(three.adoptElements.mock.lastCall).toMatchObject([[{ name: 'two' }], two.source]);
	});

	it.each(['another file', 'another copy'])('pastes nothing when %s came between', async (what) => {
		const [one, two] = [deck('one'), deck('two')];
		const { copy, paste, pasted, state } = viewer(two);
		copy(one, shape('a'));
		const done = paste();
		if (what === 'another file') state.open = deck('three');
		else copy(two, shape('b'));
		await done;
		expect(pasted).toHaveLength(0);
	});

	it('says when a paste failed, and tries again the next time', async () => {
		const [one, two] = [deck('one'), deck('two')];
		two.adoptElements.mockRejectedValueOnce(new Error('broken'));
		const { copy, paste, pasted, notify } = viewer(two);
		copy(one, shape('a'));
		await paste();
		expect(pasted).toHaveLength(0);
		expect(notify.mock.lastCall).toMatchObject([{ messageKey: 'pptx.paste.failed' }]);
		await paste();
		expect(pasted).toStrictEqual(['two']);
	});
});

it('names each reason once', () => {
	expect(pasteLeftOutToast([])).toBeUndefined();
	expect(pasteLeftOutToast(['part', 'slideLink', 'part'])).toMatchObject({
		messageKey: 'pptx.paste.leftOut.message',
		parts: [{ key: 'pptx.paste.leftOut.part' }, { key: 'pptx.paste.leftOut.slideLink' }],
	});
});
