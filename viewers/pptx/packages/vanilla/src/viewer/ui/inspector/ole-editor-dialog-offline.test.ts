import { translationsEn } from 'ooxml-ui/pptx/i18n';
import type { OlePptxElement } from 'pptx-viewer-core';
import { afterEach, expect, it, vi } from 'vitest';

import { createTranslator } from '../../i18n';
import { openOleEditorDialog } from './ole-editor-dialog';

vi.mock('./ole-content-tools', () => {
	throw new Error('offline');
});

afterEach(() => {
	document.body.innerHTML = '';
});

it('says that the editor could not be loaded, not that a change was lost', async () => {
	const onUpdateElement = vi.fn();
	const element = {
		id: 'ole1',
		type: 'ole',
		x: 0,
		y: 0,
		width: 100,
		height: 100,
		oleObjectType: 'excel',
		oleFileExtension: 'xlsx',
		oleEmbeddedData: 'data:application/octet-stream;base64,AA==',
	} as OlePptxElement;
	openOleEditorDialog(document, createTranslator(), element, { onUpdateElement });
	const error = document.querySelector<HTMLElement>('.pptxv-ole-edit-error');
	await vi.waitFor(() => expect(error?.hidden).toBe(false));
	expect(error?.textContent).toBe(translationsEn['pptx.common.loadFailed']);
	expect(document.querySelector<HTMLElement>('.pptxv-ole-edit-loading')?.hidden).toBe(true);
	expect(onUpdateElement).not.toHaveBeenCalled();
});
