// @vitest-environment happy-dom
import { buildElementClipboardPayload, noteCopySource } from 'ooxml-ui/pptx';
import type { ElementClipboardPayload, PasteTarget } from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import React, { act, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';

import { useCopiedElementsPaste } from './useCopiedElementsPaste';

const shape = { id: 'a', type: 'shape', x: 0, y: 0, width: 10, height: 10 } as PptxElement;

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

afterEach(() => {
	vi.unstubAllGlobals();
	document.body.innerHTML = '';
});

it('pastes a copy from another file as part of the open one and says what was left out', async () => {
	vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
	const [first, second] = [file('first'), file('second')];
	const handlerRef = { current: first };
	const onNotice = vi.fn();
	const copied = buildElementClipboardPayload(shape, false);
	noteCopySource(copied.elements, first);
	let paste: ReturnType<typeof useCopiedElementsPaste> | undefined;
	const slides = ['s1', 's2'].map((id) => ({ id, elements: [] }) as unknown as PptxSlide);
	const elsewhere = vi.fn();
	const setTableStyles = vi.fn();
	function Probe({ target }: { target: PasteTarget | undefined }) {
		const [clipboardPayload, setClipboardPayload] = useState<ElementClipboardPayload>(copied);
		paste = useCopiedElementsPaste({
			clipboardPayload,
			setClipboardPayload,
			handlerRef,
			onNotice,
			setTableStyles,
			slides,
			pasteTarget: target,
			pasteElsewhere: elsewhere,
		});
		return null;
	}
	const root = createRoot(document.body.appendChild(document.createElement('div')));
	const show = (target: PasteTarget | undefined): void =>
		act(() => root.render(<Probe target={target} />));
	show({ slideId: 's1' });

	const names: (string | undefined)[] = [];
	const insert = (elements: readonly PptxElement[]): void =>
		void names.push(...elements.map(({ name }) => name));
	void paste!(insert, 'keep-source-formatting');
	expect(names).toStrictEqual([undefined]);

	handlerRef.current = second;
	await act(() => paste!(insert, 'keep-source-formatting'));
	await act(() => paste!(insert, 'keep-source-formatting'));
	expect(names).toStrictEqual([undefined, 'second', 'second']);
	expect(second.adoptElements).toHaveBeenCalledOnce();
	expect(setTableStyles).toHaveBeenCalledExactlyOnceWith({ second: { styleId: 'second' } });
	expect(onNotice).toHaveBeenCalledOnce();
	expect(onNotice.mock.lastCall).toMatchObject([{ messageKey: 'pptx.paste.leftOut.message' }]);

	// Another slide is shown when the paste ends: it still goes to its own, as a clone.
	handlerRef.current = file('third');
	let done = paste!(insert, 'keep-source-formatting');
	show({ slideId: 's2' });
	await act(() => done);
	expect(names).toHaveLength(3);
	expect(elsewhere).toHaveBeenCalledExactlyOnceWith('s1', [
		expect.objectContaining({ name: 'third' }),
	]);

	// The file can no longer be edited then: nothing is inserted, and a notice says so.
	handlerRef.current = file('fourth');
	done = paste!(insert, 'keep-source-formatting');
	show(undefined);
	await act(() => done);
	expect(names).toHaveLength(3);
	expect(elsewhere).toHaveBeenCalledOnce();
	expect(onNotice.mock.lastCall).toMatchObject([{ messageKey: 'pptx.paste.stopped' }]);
	act(() => root.unmount());
});
