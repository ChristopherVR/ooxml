/** Live changes of the open file, through the real viewer. */
import { PptxHandler } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';
import { createPptxViewer } from './PptxViewer';
import type { PptxViewer } from './PptxViewer';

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

it.each([false, true])('keeps the AutoSave option as the host set it: %s', (autosave) => {
	// The options are remembered.
	localStorage.clear();
	const onToggleAutosave = vi.fn();
	const viewer = createPptxViewer(document.createElement('div'), {
		autosave,
		storage: { save: vi.fn() },
		onToggleAutosave,
	}) as PptxViewer;
	const option = () => viewer.subtitleOptionsStore()!.getOptions().save.autoSave;
	expect(option()).toBe(autosave);
	viewer.setLiveEnabled(!autosave);
	expect(option()).toBe(autosave);
	expect(viewer.isAutosaveSwitchOn()).toBe(autosave);
	expect(viewer.toggleAutosave()).toBe(false);
	// Without live changes the switch does nothing where the host allows no recovery copies.
	expect(onToggleAutosave).toHaveBeenCalledTimes(autosave ? 1 : 0);
	viewer.destroy();
});
