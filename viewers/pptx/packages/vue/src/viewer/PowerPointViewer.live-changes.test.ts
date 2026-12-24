/** Live changes of the open file, through the real `PowerPointViewer.vue`. */
import { flushPromises, mount } from '@vue/test-utils';
import { PptxHandler } from 'pptx-viewer-core';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';
import PowerPointViewer from './PowerPointViewer.vue';
import type { PowerPointViewerExpose } from './types';

describeLiveChanges({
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
