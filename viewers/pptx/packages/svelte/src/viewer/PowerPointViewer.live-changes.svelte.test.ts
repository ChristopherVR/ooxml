import JSZip from 'jszip';
import { createModifyVerifier, PptxHandler } from 'pptx-viewer-core';
import { mount, tick, unmount } from 'svelte';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';
import PowerPointViewer from './PowerPointViewer.svelte';
import type { PowerPointViewerApi } from './types';

describeLiveChanges({
	Handler: PptxHandler,
	JSZip,
	createModifyVerifier,
	settle: async () => {
		await tick();
		await new Promise((resolve) => setTimeout(resolve, 0));
		await tick();
	},
	mount({ content, onLiveStatus, canEdit, ...options }) {
		const target = document.createElement('div');
		document.body.append(target);
		let host = $state.raw({
			...options,
			source: content,
			editable: canEdit,
			onlivestatus: onLiveStatus,
		});
		type Host = typeof host;
		const props = {} as Host;
		for (const key of Object.keys(host) as (keyof Host)[])
			Object.defineProperty(props, key, { enumerable: true, get: () => host[key] });
		const app = mount(PowerPointViewer, { target, props });
		return {
			api: () => app as unknown as PowerPointViewerApi,
			root: target,
			update({ content: source, ...changed }) {
				host = { ...host, ...changed, ...(source && { source }) };
			},
			unmount() {
				void unmount(app);
				target.remove();
			},
		};
	},
});
