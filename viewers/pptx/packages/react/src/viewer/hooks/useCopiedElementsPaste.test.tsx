// @vitest-environment happy-dom
import { buildElementClipboardPayload, noteCopySource } from 'ooxml-ui/pptx';
import type { ElementClipboardPayload } from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler } from 'pptx-viewer-core';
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
	noteCopySource([copied.element], first);
	let paste: ReturnType<typeof useCopiedElementsPaste> | undefined;
	function Probe() {
		const [clipboardPayload, setClipboardPayload] = useState<ElementClipboardPayload>(copied);
		paste = useCopiedElementsPaste({
			clipboardPayload,
			setClipboardPayload,
			handlerRef,
			onNotice,
		});
		return null;
	}
	const root = createRoot(document.body.appendChild(document.createElement('div')));
	act(() => root.render(<Probe />));

	const names: (string | undefined)[] = [];
	const insert = (element: PptxElement): void => void names.push(element.name);
	void paste!(insert);
	expect(names).toStrictEqual([undefined]);

	handlerRef.current = second;
	await act(() => paste!(insert));
	await act(() => paste!(insert));
	expect(names).toStrictEqual([undefined, 'second', 'second']);
	expect(second.adoptElements).toHaveBeenCalledOnce();
	expect(onNotice).toHaveBeenCalledOnce();
	expect(onNotice.mock.lastCall).toMatchObject([{ messageKey: 'pptx.paste.leftOut.message' }]);
	act(() => root.unmount());
});
