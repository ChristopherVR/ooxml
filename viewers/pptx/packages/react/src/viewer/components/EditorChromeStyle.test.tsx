// @vitest-environment happy-dom
/**
 * The chrome sheet selects panes and wrappers by state attributes instead of `:has()` (which
 * restyled the editor on every slide switch); the component that renders the sheet also keeps
 * those attributes current, and stops when it unmounts.
 */
import React, { act } from 'react';
import { createRoot } from 'react-dom/client';
import { expect, test } from 'vitest';

import { EditorChromeStyle } from './EditorChromeStyle';

test('writes the chrome state attributes on mount and removes them on unmount', () => {
	const container = document.createElement('div');
	document.body.append(container);
	const root = createRoot(container);
	act(() =>
		root.render(
			<div data-pptx-editor-chrome=''>
				<EditorChromeStyle />
				<div data-pptx-chrome='body'>
					<main>
						<div data-pptx-viewport='' />
					</main>
				</div>
			</div>,
		),
	);
	const stage = container.querySelector('main')!;
	expect(stage.getAttribute('data-pptx-viewport-host')).toBe('true');
	act(() => root.unmount());
	expect(stage.hasAttribute('data-pptx-viewport-host')).toBe(false);
	container.remove();
});
