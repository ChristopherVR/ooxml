// @vitest-environment jsdom
import { afterEach, beforeAll, describe, expect, it, vi } from 'vitest';

import { registerPptxWebControls } from '../../web-components';
import { resolveCustomization } from '../customization/customization-resolve';
import type { ViewerCustomization } from '../customization/customization-types';
import { bindPptxOptionsDialog, type PptxOptionsDialogElement } from './options-dialog-binding';
import { DEFAULT_VIEWER_OPTIONS, mergeViewerOptions } from './viewer-options';

describe('the Comments section of File > Options > Advanced', () => {
	beforeAll(() => registerPptxWebControls());
	afterEach(() => document.body.replaceChildren());

	function sections(commentReadState?: boolean, customization: ViewerCustomization = {}) {
		const dialog = document.createElement('pptx-ui-options-dialog') as PptxOptionsDialogElement;
		document.body.append(dialog);
		const binding = bindPptxOptionsDialog(dialog, {
			setOption: vi.fn(),
			restoreOptions: vi.fn(),
			resetOptions: vi.fn(),
			close: vi.fn(),
		});
		const input = {
			options: DEFAULT_VIEWER_OPTIONS,
			t: (key: string) => key,
			customization: resolveCustomization(customization),
			aiEnabled: false,
			...(commentReadState === undefined ? {} : { commentReadState }),
		};
		binding.sync(input);
		const shown = dialog.categories;
		// Equal input keeps the same categories, so an open dialog is not drawn again.
		binding.sync({ ...input });
		expect(dialog.categories).toBe(shown);
		return shown.find(({ id }) => id === 'advanced')!.sections;
	}
	const comments = (...args: Parameters<typeof sections>) =>
		sections(...args).find(({ id }) => id === 'comments');

	it('is left out until the binding tracks which comments were read', () => {
		expect(comments()).toBeUndefined();
		expect(comments(false)).toBeUndefined();
		expect(sections().length).toBeGreaterThan(5);
	});

	it('offers the three settings once it does', () => {
		expect(comments(true)?.controls.map(({ key }) => key)).toEqual([
			'advanced.showUnreadComments',
			'advanced.commentReadTrigger',
			'advanced.rememberReadComments',
		]);
	});

	it('is left out when the host turned read state, or comments, off', () => {
		expect(comments(true, { comments: { readState: { enabled: false } } })).toBeUndefined();
		expect(comments(true, { disabledFeatures: ['comments'] })).toBeUndefined();
	});

	it('is on by default, by viewing the slide, and remembered', () => {
		expect(mergeViewerOptions(undefined).advanced).toMatchObject({
			showUnreadComments: true,
			commentReadTrigger: 'slide',
			rememberReadComments: true,
		});
	});
});
