/**
 * The chrome sheet selects panes and wrappers by state attributes instead of `:has()` (which
 * restyled the editor on every slide switch); the component that renders the sheet also keeps
 * those attributes current, and stops when it unmounts.
 */
import { flushSync, mount, unmount } from 'svelte';
import { expect, test } from 'vitest';

import EditorChromeStyle from './EditorChromeStyle.svelte';

test('writes the chrome state attributes on mount and removes them on unmount', () => {
	const root = document.createElement('div');
	root.setAttribute('data-pptx-editor-chrome', '');
	root.innerHTML = '<div data-pptx-chrome="body"><main><div data-pptx-viewport></div></main></div>';
	document.body.append(root);
	const component = mount(EditorChromeStyle, { target: root });
	flushSync();
	const stage = root.querySelector('main')!;
	expect(stage.getAttribute('data-pptx-viewport-host')).toBe('true');
	unmount(component);
	expect(stage.hasAttribute('data-pptx-viewport-host')).toBe(false);
	root.remove();
});
