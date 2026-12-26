import { flushPromises, mount } from '@vue/test-utils';
/** Files written while a macro runs, through the real `PowerPointViewer.vue`. */
import { PptxHandler } from 'pptx-viewer-core';

import { describeMacroTurns } from '../../../shared/test-utils/macro-turns-contract.mjs';
import PowerPointViewer from './PowerPointViewer.vue';
import type { PowerPointViewerExpose } from './types';

describeMacroTurns({
	Handler: PptxHandler,
	async settle() {
		await flushPromises();
		await new Promise((resolve) => setTimeout(resolve, 20));
	},
	async mount(props) {
		const wrapper = mount(PowerPointViewer, { props, attachTo: document.body });
		return {
			api: () => wrapper.vm as unknown as PowerPointViewerExpose,
			root: wrapper.element.parentElement!,
			update: (next) => wrapper.setProps(next),
			unmount: () => wrapper.unmount(),
		};
	},
});
