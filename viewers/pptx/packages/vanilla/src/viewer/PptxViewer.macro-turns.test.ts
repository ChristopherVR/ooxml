/** Files written while a macro runs, through the real viewer. */
import { PptxHandler } from 'pptx-viewer-core';

import { describeMacroTurns } from '../../../shared/test-utils/macro-turns-contract.mjs';
import { createPptxViewer } from './PptxViewer';

describeMacroTurns({
	Handler: PptxHandler,
	settle: () =>
		new Promise((resolve) => {
			setTimeout(resolve, 10);
		}),
	async mount({ content, canEdit, ...options }) {
		const root = document.createElement('div');
		document.body.append(root);
		// The viewer reads the host's own object, so what the host changes in it applies.
		const own = { ...options, source: content, editable: canEdit, googleFonts: false as const };
		const viewer = createPptxViewer(root, own);
		return {
			api: () => viewer,
			root,
			async update({ content: next, ...changed }) {
				Object.assign(own, changed);
				if (next) await viewer.loadFile(next);
			},
			unmount() {
				viewer.destroy();
				root.remove();
			},
		};
	},
});
