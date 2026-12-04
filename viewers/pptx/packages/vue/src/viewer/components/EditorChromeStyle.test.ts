/**
 * The chrome sheet selects panes and wrappers by state attributes instead of `:has()` (which
 * restyled the editor on every slide switch); the component that renders the sheet also keeps
 * those attributes current, and stops when it unmounts.
 */
import { mount } from '@vue/test-utils';
import { expect, test } from 'vitest';
import { defineComponent, h } from 'vue';

import EditorChromeStyle from './EditorChromeStyle';

const Host = defineComponent({
	setup: () => () =>
		h('div', { 'data-pptx-editor-chrome': '' }, [
			h(EditorChromeStyle),
			h('div', { 'data-pptx-chrome': 'body' }, [
				h('main', [h('div', { 'data-pptx-viewport': '' })]),
			]),
		]),
});

test('writes the chrome state attributes on mount and removes them on unmount', () => {
	const wrapper = mount(Host, { attachTo: document.body });
	const stage = wrapper.element.querySelector('main')!;
	expect(stage.getAttribute('data-pptx-viewport-host')).toBe('true');
	wrapper.unmount();
	expect(stage.hasAttribute('data-pptx-viewport-host')).toBe(false);
});
