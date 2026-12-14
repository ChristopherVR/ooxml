// @vitest-environment happy-dom
import { modalActiveElement } from 'ooxml-ui/pptx';
import React, { act, useRef } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, test } from 'vitest';

import { useSlideSorterFocus } from './useSlideSorterFocus';

function Sorter() {
	const panel = useRef<HTMLDivElement>(null);
	const close = useSlideSorterFocus(panel);
	return (
		<div ref={panel}>
			<button ref={close} type='button'>
				Close
			</button>
		</div>
	);
}

test('returns focus to the original shadow-root status button', () => {
	const host = document.createElement('div');
	const opener = document.createElement('button');
	host.attachShadow({ mode: 'open' }).append(opener);
	const container = document.createElement('div');
	document.body.append(host, container);
	const root = createRoot(container);
	try {
		opener.focus();
		act(() => root.render(<Sorter />));

		expect(modalActiveElement(document)).toBe(container.querySelector('button'));

		act(() => root.render(null));

		expect(modalActiveElement(document)).toBe(opener);
	} finally {
		act(() => root.unmount());
		host.remove();
		container.remove();
	}
});

test.each(['focus moved', 'opener disabled', 'opener removed'])(
	'does not pull focus back when %s',
	(scenario) => {
		const opener = document.createElement('button');
		const outside = document.createElement('button');
		const container = document.createElement('div');
		document.body.append(opener, outside, container);
		const root = createRoot(container);
		try {
			opener.focus();
			act(() => root.render(<Sorter />));

			expect(modalActiveElement(document)).toBe(container.querySelector('button'));

			if (scenario === 'focus moved') {
				outside.focus();
			} else if (scenario === 'opener disabled') {
				opener.disabled = true;
			} else {
				opener.remove();
			}
			act(() => root.render(null));

			expect(modalActiveElement(document)).not.toBe(opener);

			if (scenario === 'focus moved') {
				expect(modalActiveElement(document)).toBe(outside);
			}
		} finally {
			act(() => root.unmount());
			opener.remove();
			outside.remove();
			container.remove();
		}
	},
);
