import { resolveCustomization } from 'ooxml-ui/pptx';
import type { ViewerCustomization } from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { afterEach, describe, expect, it, vi } from 'vitest';

import { createTranslator } from '../i18n';
import { allButtons } from './dialog-footer.test-support';
import { openHyperlinkEditDialog } from './hyperlink-edit-dialog';
import { openPrintSettingsDialog } from './print-settings-dialog';
import { NO_REGIONS } from './region-set';
import type { RegionSet, RegionSupport } from './region-set';

afterEach(() => document.body.replaceChildren());

const regionsWith = (dialogHooks: ViewerCustomization['dialogHooks']): RegionSet => ({
	...NO_REGIONS,
	support: {
		getResolved: () => resolveCustomization({ dialogHooks }),
	} as unknown as RegionSupport,
});
const press = (label: string) =>
	allButtons(document)
		.find((button) => button.textContent?.trim() === label)!
		.click();
const element = { id: 'a', type: 'shape', x: 0, y: 0, width: 1, height: 1 } as PptxElement;

describe('dialog hooks', () => {
	it('checks a link before it is applied, and lets the host take over', () => {
		const onApply = vi.fn();
		let handled = false;
		const regions = regionsWith({
			hyperlink: {
				draft: () => ({ url: 'http://draft.test' }),
				validate: ({ url }) => (url.startsWith('https://') ? undefined : 'Use https'),
				apply: () => {
					handled = true;
					return false;
				},
			},
		});
		openHyperlinkEditDialog(document, createTranslator(), element, onApply, regions);
		const input = document.querySelector<HTMLInputElement>('input')!;
		expect(input.value).toBe('http://draft.test');
		press('Apply');
		expect(document.querySelector('p[role="alert"]')!.textContent).toBe('Use https');
		input.value = 'https://new.test';
		press('Apply');
		expect(handled).toBe(true);
		expect(onApply).not.toHaveBeenCalled();
		expect(document.querySelector('p[role="alert"]')).toBeNull();
	});

	it('prints what the host made of the settings', () => {
		const onPrint = vi.fn();
		const regions = regionsWith({
			print: { draft: () => ({ printWhat: 'notes' }), apply: () => ({ colorMode: 'grayscale' }) },
		});
		openPrintSettingsDialog(document, createTranslator(), 4, onPrint, undefined, regions);
		press('Print');
		expect(onPrint).toHaveBeenCalledWith(
			expect.objectContaining({ printWhat: 'notes', colorMode: 'grayscale', customRangeTo: 4 }),
		);
	});
});
