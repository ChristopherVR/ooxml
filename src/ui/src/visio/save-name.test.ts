// A saved drawing is named by the content type the save wrote, never by the name it was opened
// under: Visio refuses a file whose extension does not match its content type.
import { createVsdx } from 'ooxml-core/visio';
import { setVbaProjectInPackage } from 'ooxml-core/opc/vba';
import { describe, expect, it } from 'vitest';
import { savedDrawingExtension, storageFileName } from './viewer-file-commands';

const PROJECT = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3);

describe('Visio save names', () => {
	it('names a macro-free drawing .vsdx even when it was opened as .vsdm', async () => {
		const plain = await createVsdx();
		expect(await savedDrawingExtension('Plan.vsdm', plain)).toBe('vsdx');
		expect(storageFileName('Plan.vsdm', 'vsdx')).toBe('Plan.vsdx');
	});

	it('names a macro-enabled drawing .vsdm even when it was opened as .vsdx', async () => {
		const { bytes } = await setVbaProjectInPackage(await createVsdx(), PROJECT);
		expect(await savedDrawingExtension('Plan.vsdx', bytes)).toBe('vsdm');
	});

	it('follows the name when the bytes are not a package it can read', async () => {
		expect(await savedDrawingExtension('Plan.vsdm', Uint8Array.of(1, 2, 3))).toBe('vsdm');
	});
});
