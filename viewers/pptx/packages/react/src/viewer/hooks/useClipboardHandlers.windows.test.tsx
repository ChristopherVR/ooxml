// @vitest-environment happy-dom
import type { ElementClipboardPayload } from 'ooxml-ui/pptx';
import type { PptxElement, PptxHandler, PptxSlide } from 'pptx-viewer-core';
import React, { act, useState } from 'react';
import { createRoot } from 'react-dom/client';
import { afterEach, expect, it, vi } from 'vitest';

import type { ClipboardHandlers } from './element-manipulation-types';
import { useClipboardHandlers } from './useClipboardHandlers';
import type { EditorHistoryResult } from './useEditorHistory';
import type { ElementOperations } from './useElementOperations';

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

const box = (id: string, text: string) =>
	({ id, type: 'shape', x: 0, y: 0, width: 10, height: 10, text }) as PptxElement;

afterEach(() => {
	vi.unstubAllGlobals();
	document.body.innerHTML = '';
});

it('copies to other windows while the host allows it, and pastes what came from one', () => {
	const written = stubClipboardTypes();
	vi.stubGlobal('IS_REACT_ACT_ENVIRONMENT', true);
	const handler = { copySource: () => handler, ownsCopySource: () => true };
	const slide = { id: 's1', elements: [box('a', 'Alpha')] } as unknown as PptxSlide;
	let elements = [...slide.elements];
	const ops = {
		activeElements: elements,
		updateActiveElements: (change: (all: PptxElement[]) => PptxElement[]) => {
			elements = change(elements);
		},
		applySelection: vi.fn(),
		clearSelection: vi.fn(),
	} as unknown as ElementOperations;
	let handlers: ClipboardHandlers | undefined;
	let payload: ElementClipboardPayload | null = null;
	function Probe({ betweenWindows }: { betweenWindows: boolean }) {
		const [clipboardPayload, setClipboardPayload] = useState<ElementClipboardPayload | null>(null);
		payload = clipboardPayload;
		handlers = useClipboardHandlers({
			activeSlide: slide,
			activeSlideIndex: 0,
			selectedElement: slide.elements[0]!,
			effectiveSelectedIds: ['a'],
			editTemplateMode: false,
			clipboardPayload,
			setClipboardPayload,
			handlerRef: { current: handler as unknown as PptxHandler },
			slides: [slide],
			pasteTarget: { slideId: 's1' },
			ops,
			history: { markDirty: vi.fn() } as unknown as EditorHistoryResult,
			betweenWindows,
		});
		return null;
	}
	const root = createRoot(document.body.appendChild(document.createElement('div')));
	act(() => root.render(<Probe betweenWindows />));
	act(() => handlers!.handleCopy());
	expect(written.at(-1)).toContain(BETWEEN_WINDOWS);
	const received = [box('b', 'Beta')];
	act(() => handlers!.pasteReceived(received));
	expect(payload!.elements[0]).toBe(received[0]);
	expect(elements).toMatchObject([{ text: 'Alpha' }, { text: 'Beta' }]);

	act(() => root.render(<Probe betweenWindows={false} />));
	act(() => handlers!.handleCopy());
	expect(written.at(-1)).not.toContain(BETWEEN_WINDOWS);
	act(() => root.unmount());
});
