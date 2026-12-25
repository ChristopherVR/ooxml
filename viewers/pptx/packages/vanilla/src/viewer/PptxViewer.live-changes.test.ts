/** Live changes of the open file, through the real viewer. */
import JSZip from 'jszip';
import { createModifyVerifier, PptxHandler } from 'pptx-viewer-core';
import { expect, it, vi } from 'vitest';

import { describeLiveChanges } from '../../../shared/test-utils/live-changes-contract.mjs';
import { createPptxViewer } from './PptxViewer';
import type { PptxViewer } from './PptxViewer';

describeLiveChanges({
	Handler: PptxHandler,
	JSZip,
	createModifyVerifier,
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
