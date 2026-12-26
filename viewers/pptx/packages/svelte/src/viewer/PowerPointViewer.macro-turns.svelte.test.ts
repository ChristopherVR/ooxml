import { PptxHandler } from 'pptx-viewer-core';
import { mount, tick, unmount } from 'svelte';

import { describeMacroTurns } from '../../../shared/test-utils/macro-turns-contract.mjs';
import PowerPointViewer from './PowerPointViewer.svelte';
import type { PowerPointViewerApi } from './types';

describeMacroTurns({
	Handler: PptxHandler,
	settle: async () => {
		await tick();
		await new Promise((resolve) => setTimeout(resolve, 0));
		await tick();
	},
	mount({ content, canEdit, ...options }) {
		const target = document.createElement('div');
		document.body.append(target);
		let host = $state.raw({
			...options,
			source: content,
			editable: canEdit,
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
