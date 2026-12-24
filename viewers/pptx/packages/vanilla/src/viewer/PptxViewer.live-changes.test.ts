/** Live changes of the open file, through the real viewer. */
import { PptxHandler } from 'pptx-viewer-core';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';
import { createPptxViewer } from './PptxViewer';

describeLiveChanges({
	Handler: PptxHandler,
	settle: () =>
		new Promise((resolve) => {
			setTimeout(resolve, 10);
		}),
	async mount({ content, canEdit, ...options }) {
		const root = document.createElement('div');
		document.body.append(root);
		const viewer = createPptxViewer(root, {
			...options,
			source: content,
			editable: canEdit,
			googleFonts: false,
		});
		return {
			api: () => viewer,
			root,
			unmount() {
				viewer.destroy();
				root.remove();
			},
		};
	},
});
