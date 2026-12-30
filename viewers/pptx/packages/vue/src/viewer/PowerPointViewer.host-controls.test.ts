import { flushPromises, mount } from '@vue/test-utils';
/** The host's own drawing toolbar and assistant, through the real `PowerPointViewer.vue`. */
import { PptxHandler } from 'pptx-viewer-core';

import { describeHostControls } from '../../../shared/test-utils/host-controls-contract.mjs';
import PowerPointViewer from './PowerPointViewer.vue';
import type { PowerPointViewerExpose } from './types';

describeHostControls({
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
			unmount: () => wrapper.unmount(),
		};
	},
});
