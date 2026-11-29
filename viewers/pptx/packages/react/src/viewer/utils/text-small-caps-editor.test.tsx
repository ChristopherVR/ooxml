// @vitest-environment happy-dom
import type { PptxElement } from 'pptx-viewer-core';
import { act } from 'react';
import { createRoot } from 'react-dom/client';
import type { Root } from 'react-dom/client';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { renderTextSegments } from './text-paragraph-render';

const roots: Root[] = [];
afterEach(() => {
	for (const root of roots.splice(0)) {
		act(() => root.unmount());
	}
	document.body.replaceChildren();
});

describe('small caps in the inline editor', () => {
	it('writes the parts into an empty run span and re-splits them as they are typed into', async () => {
		(globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = true;
		const element = {
			id: 'caps',
			type: 'text',
			x: 0,
			y: 0,
			width: 400,
			height: 100,
			textStyle: { fontSize: 20 },
			textSegments: [{ text: 'Ab', style: { textCaps: 'small', fontSize: 20 } }],
		} as unknown as PptxElement;
		const editor = document.createElement('div');
		editor.contentEditable = 'true';
		document.body.append(editor);
		const root = createRoot(editor);
		roots.push(root);
		act(() =>
			root.render(
				<>
					{renderTextSegments(
						element,
						'#000000',
						undefined,
						undefined,
						undefined,
						undefined,
						undefined,
						undefined,
						undefined,
						undefined,
						undefined,
						true,
					)}
				</>,
			),
		);
		const span = editor.querySelector<HTMLElement>('[data-seg-idx="0"]')!;
		expect(span.textContent).toBe('Ab');
		// The editors' small caps helper loads on demand (the view starts loading it).
		await vi.waitFor(() => expect(span.querySelector('[data-pptx-caps-part]')).not.toBeNull());
		const small = span.querySelector<HTMLElement>('[data-pptx-caps-part="small"]')!;
		expect([small.textContent, small.style.fontSize, small.style.textTransform]).toStrictEqual([
			'b',
			'0.8em',
			'uppercase',
		]);
		// Type "C" then "d" after the lowercase part, as the browser does, then re-split.
		(small.firstChild as Text).data = 'bCd';
		document.getSelection()!.collapse(small.firstChild, 3);
		editor.dispatchEvent(new Event('input', { bubbles: true }));
		expect(
			[...span.querySelectorAll('[data-pptx-caps-part]')].map((part) => [
				part.textContent,
				part.getAttribute('data-pptx-caps-part'),
			]),
		).toStrictEqual([
			['A', ''],
			['b', 'small'],
			['C', ''],
			['d', 'small'],
		]);
	});
});
