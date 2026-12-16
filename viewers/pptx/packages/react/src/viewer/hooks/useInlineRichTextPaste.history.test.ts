// @vitest-environment happy-dom
import { flushSync } from 'react-dom';
import { describe, expect, it, vi } from 'vitest';

import { createInlineRichTextPasteOptions } from './useInlineRichTextPaste';

vi.mock(import('react-dom'), async (original) => ({
	...(await original()),
	flushSync: vi.fn((run: () => unknown) => run()),
}));

describe('react inline rich paste history', () => {
	it('renders the blur commit before the paste is written, so typing and paste are two steps', () => {
		const order: string[] = [];
		vi.mocked(flushSync).mockImplementation(((run: () => unknown) => {
			order.push('flush:start');
			const value = run();
			order.push('flush:end');
			return value;
		}) as typeof flushSync);
		const editingId = { current: 'tb1' as string | null };
		const options = createInlineRichTextPasteOptions(() => ({
			elementLookup: new Map(),
			inlineEditingElementIdRef: editingId,
			setInlineEditingElementId: (id) => {
				order.push(`editing:${id}`);
			},
			setInlineEditingText: () => undefined,
			updateElementById: () => {
				order.push('paste');
			},
		}));
		options.cancelEdit();
		options.updateElement('tb1', { text: 'x', textSegments: [] });

		expect(order).toStrictEqual(['flush:start', 'editing:null', 'flush:end', 'paste']);
	});
});
