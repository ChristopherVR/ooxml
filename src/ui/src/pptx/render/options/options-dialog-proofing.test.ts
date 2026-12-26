// @vitest-environment jsdom
import { afterEach, beforeAll, expect, it, vi } from 'vitest';

import { registerPptxWebControls } from '../../web-components';
import { resolveCustomization } from '../customization/customization-resolve';
import { bindPptxOptionsDialog, type PptxOptionsDialogElement } from './options-dialog-binding';
import { DEFAULT_VIEWER_OPTIONS } from './viewer-options';

beforeAll(() => registerPptxWebControls());
afterEach(() => document.body.replaceChildren());

it.each([
	[true, /goes to that service/],
	[false, undefined],
])('says where the text goes while typing (asYouType: %s)', (asYouType, info) => {
	const dialog = document.createElement('pptx-ui-options-dialog') as PptxOptionsDialogElement;
	document.body.append(dialog);
	const binding = bindPptxOptionsDialog(dialog, {
		setOption: vi.fn(),
		restoreOptions: vi.fn(),
		resetOptions: vi.fn(),
		close: vi.fn(),
	});
	binding.sync({
		options: DEFAULT_VIEWER_OPTIONS,
		t: (key) => (key === 'pptx.addIns.manifestLocale' ? 'en' : key),
		customization: resolveCustomization({
			proofing: { asYouType, spelling: { check: async () => ({}) } },
		}),
		aiEnabled: false,
	});
	const control = dialog.categories
		.find(({ id }) => id === 'proofing')!
		.sections.flatMap(({ controls }) => controls)
		.find(({ key }) => key === 'proofing.checkSpellingAsYouType')!;
	if (info) expect(control.info).toMatch(info);
	else expect(control.info).toBeUndefined();
	binding.dispose();
});
