/** The host's own drawing toolbar and assistant, through the real viewer. */
import { PptxHandler } from 'pptx-viewer-core';

import { describeHostControls } from '../../../shared/test-utils/host-controls-contract.mjs';
import { createPptxViewer } from './PptxViewer';

describeHostControls({
	Handler: PptxHandler,
	settle: () =>
		new Promise((resolve) => {
			setTimeout(resolve, 10);
		}),
	mount({ content, canEdit, onActiveToolChange }) {
		const root = document.createElement('div');
		document.body.append(root);
		const viewer = createPptxViewer(root, {
			source: content,
			editable: canEdit,
			googleFonts: false,
			onActiveToolChange,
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
