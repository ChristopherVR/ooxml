import { PptxHandler } from 'pptx-viewer-core';
import { mount, tick, unmount } from 'svelte';

import { describeHostControls } from '../../../shared/test-utils/host-controls-contract.mjs';
import PowerPointViewer from './PowerPointViewer.svelte';
import type { PowerPointViewerApi } from './types';

describeHostControls({
	Handler: PptxHandler,
	settle: async () => {
		await tick();
		await new Promise((resolve) => setTimeout(resolve, 0));
		await tick();
	},
	mount({ content, canEdit, onActiveToolChange }) {
		const target = document.createElement('div');
		document.body.append(target);
		const app = mount(PowerPointViewer, {
			target,
			props: { source: content, editable: canEdit, onactivetoolchange: onActiveToolChange },
		});
		return {
			api: () => app as unknown as PowerPointViewerApi,
			root: target,
			unmount() {
				void unmount(app);
				target.remove();
			},
		};
	},
});
