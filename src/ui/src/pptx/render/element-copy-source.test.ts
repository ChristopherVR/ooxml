import type {
	AdoptedElements,
	ElementCopySource,
	ParsedTableStyleMap,
	PptxElement,
	PptxSlide,
} from 'ooxml-core/pptx';
import { describe, expect, it, vi } from 'vitest';

import { roomSpace } from './collaboration-sync';
import {
	noteCopySource,
	pasteCopiedElements,
	pasteLayer,
	pasteLeftOutToast,
	withElementsOnSlide,
	type CopiedElementsHost,
	type CopyDeck,
	type PasteTarget,
} from './element-copy-source';

vi.mock(import('./collaboration-sync'), async (original) => ({
	...(await original()),
	roomSpace: vi.fn(() => undefined),
}));

const shape = (id: string): PptxElement =>
	({ id, type: 'shape', x: 0, y: 0, width: 10, height: 10 }) as PptxElement;

/** A deck that takes elements over by renaming them. */
function deck(name: string, leftOut: 'part'[] = []) {
	const source = { name } as unknown as ElementCopySource;
	return {
		source,
		copySource: () => source,
		ownsCopySource: (other: ElementCopySource) => other === source,
		adoptElements: vi.fn(
			async (elements: readonly PptxElement[], ..._rest: unknown[]): Promise<AdoptedElements> => ({
				elements: elements.map((element) => ({ ...element, name })),
				leftOut,
			}),
		),
	};
}

const slideOf = (id: string): PptxSlide =>
	({ id, rId: id, slideNumber: 1, elements: [] }) as unknown as PptxSlide;

function viewer(open: CopyDeck | null) {
	const state = {
		open,
		clipboard: [] as readonly PptxElement[],
		slides: [slideOf('s1'), slideOf('s2')],
		target: { slideId: 's1' } as PasteTarget | undefined,
	};
	const pasted: (string | undefined)[] = [];
	const elsewhere: (string | undefined)[] = [];
	const notify = vi.fn();
	const host: CopiedElementsHost = {
		elements: () => state.clipboard,
		deck: () => state.open,
		slides: () => state.slides,
		target: () => state.target,
		replace: (elements) => (state.clipboard = elements),
		notify,
		paste: (elements, slideId) => {
			pasted.push(...elements.map(({ name }) => name));
			elsewhere.push(slideId);
		},
	};
	const said = (): string[] => notify.mock.calls.map(([toast]) => toast.messageKey);
	const copy = (from: CopyDeck | null, ...elements: PptxElement[]): void => {
		state.clipboard = elements;
		noteCopySource(elements, from);
	};
	const paste = (target?: PasteTarget): Promise<void> => pasteCopiedElements(host, target);
	return { state, host, pasted, elsewhere, notify, said, copy, paste };
}

describe('table styles', () => {
	const styles = (id: string) => ({ [id]: { styleId: id } });

	it('are given as they are in both files, and taken over once', async () => {
		const [one, two] = [deck('one'), deck('two')];
		two.adoptElements.mockImplementation(async (elements) => ({
			elements: [...elements],
			leftOut: [],
			tableStyles: styles('new'),
		}));
		const { state, host, said, notify } = viewer(two);
		let own: ParsedTableStyleMap = styles('own');
		host.tableStyles = () => own;
		host.setTableStyles = vi.fn((next) => void (own = next));
		state.clipboard = [shape('a')];
		noteCopySource(state.clipboard, one, styles('theirs'));
		vi.mocked(roomSpace).mockReturnValue({ left: 1 });
		await Promise.all([pasteCopiedElements(host), pasteCopiedElements(host)]);
		vi.mocked(roomSpace).mockReturnValue(undefined);
		expect(two.adoptElements.mock.lastCall?.slice(1)).toEqual([
			one.source,
			{ left: 1 },
			{ source: styles('theirs'), own: styles('own') },
		]);
		expect(host.setTableStyles).toHaveBeenCalledOnce();
		expect(own).toEqual({ ...styles('own'), ...styles('new') });
		expect(said()).toEqual(['pptx.paste.stylesNotShared']);
		expect(notify).toHaveBeenCalledOnce();
	});
});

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
		expect(two.adoptElements).toHaveBeenCalledExactlyOnceWith([element], one.source, undefined, {});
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
		expect(three.adoptElements.mock.lastCall).toMatchObject([
			[{ name: 'two' }],
			two.source,
			undefined,
			{},
		]);
	});

	it('asks for no more than the shared session still takes', async () => {
		const [one, two] = [deck('one'), deck('two')];
		const { copy, paste, state } = viewer(two);
		copy(one, shape('a'));
		const space = { left: 1234, hostStoresFiles: true };
		vi.mocked(roomSpace).mockReturnValueOnce(space);
		await paste();
		expect(roomSpace).toHaveBeenLastCalledWith(state.slides);
		expect(two.adoptElements.mock.lastCall).toMatchObject([[{ id: 'a' }], one.source, space, {}]);
	});

	it('goes to the slide it was made on, though another is shown by then', async () => {
		const { copy, paste, pasted, elsewhere, state } = viewer(deck('two'));
		copy(deck('one'), shape('a'));
		const done = paste();
		state.target = { slideId: 's2' };
		await done;
		expect(pasted).toStrictEqual(['two']);
		expect(elsewhere).toStrictEqual(['s1']);
	});

	it('goes to the slide it is given, which need not be the one that is shown', async () => {
		const { copy, paste, elsewhere } = viewer(deck('two'));
		copy(deck('one'), shape('a'));
		await paste({ slideId: 's2' });
		expect(elsewhere).toStrictEqual(['s2']);
	});

	it.each<[string, PasteTarget | undefined, PasteTarget | undefined, string[], string]>([
		['its slide was deleted', undefined, { slideId: 's2' }, ['s2'], 'slideGone'],
		[
			'its master was left',
			{ slideId: 's1', layer: 'template' },
			{ slideId: 's1' },
			['s1'],
			'slideGone',
		],
		['the file can no longer be edited', undefined, undefined, ['s1', 's2'], 'stopped'],
	])('pastes nothing when %s, and says so', async (_what, first, then, slides, reason) => {
		const { copy, paste, pasted, said, state } = viewer(deck('two'));
		copy(deck('one'), shape('a'));
		if (first) state.target = first;
		const done = paste();
		state.target = then;
		state.slides = slides.map(slideOf);
		await done;
		expect(pasted).toStrictEqual([]);
		expect(said()).toStrictEqual([`pptx.paste.${reason}`]);
	});

	it('pastes nothing into another file that was opened meanwhile, and says so', async () => {
		const { copy, paste, pasted, said, state } = viewer(deck('two'));
		copy(deck('one'), shape('a'));
		const done = paste();
		state.open = deck('three');
		await done;
		expect(pasted).toStrictEqual([]);
		expect(said()).toStrictEqual(['pptx.paste.stopped']);
	});

	it('goes on in the same file when that was opened again, as a save does', async () => {
		const two = deck('two');
		const { copy, paste, pasted, said, state } = viewer(two);
		copy(deck('one'), shape('a'));
		const done = paste();
		const again = deck('two again');
		state.open = { ...again, ownsCopySource: (other) => other === two.source };
		await done;
		expect(pasted).toStrictEqual(['two again']);
		expect(said()).toStrictEqual([]);
	});

	it('still pastes what it was made with when something else was copied meanwhile', async () => {
		const two = deck('two');
		const { copy, paste, pasted, state } = viewer(two);
		copy(deck('one'), shape('a'));
		const done = paste();
		copy(two, shape('b'));
		await done;
		expect(pasted).toStrictEqual(['two']);
		expect(state.clipboard.map(({ id }) => id)).toStrictEqual(['b']);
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

it('names what a paste goes into besides a slide', () => {
	expect(pasteLayer(null)).toBeUndefined();
	expect(pasteLayer(null, true)).toBe('template');
	const master = { tab: 'slides', masterIndex: 0, layoutIndex: null } as const;
	expect(pasteLayer(master, true)).not.toBe(pasteLayer({ ...master, layoutIndex: 1 }));
});

it('adds elements to one slide and leaves the others as they are', () => {
	const slides = [slideOf('s1'), slideOf('s2')];
	const next = withElementsOnSlide(slides, 's2', [shape('a')]);
	expect(next.map(({ elements }) => elements.length)).toStrictEqual([0, 1]);
	expect(next[0]).toBe(slides[0]);
	expect(slides[1]!.elements).toStrictEqual([]);
});
