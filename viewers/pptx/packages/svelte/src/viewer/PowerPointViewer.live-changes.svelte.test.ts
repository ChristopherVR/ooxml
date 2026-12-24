import { PptxHandler } from 'pptx-viewer-core';
import { mount, tick, unmount } from 'svelte';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';
import PowerPointViewer from './PowerPointViewer.svelte';
import type { PowerPointViewerApi } from './types';

describeLiveChanges({
	Handler: PptxHandler,
	settle: async () => {
		await tick();
		await new Promise((resolve) => setTimeout(resolve, 0));
		await tick();
	},
	mount({ content, onLiveStatus, canEdit, ...options }) {
		const target = document.createElement('div');
		document.body.append(target);
		const app = mount(PowerPointViewer, {
			target,
			props: { ...options, source: content, editable: canEdit, onlivestatus: onLiveStatus },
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
