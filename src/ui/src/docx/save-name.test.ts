// A saved document is named by the content type the save wrote, never by the name it was opened
// under: Word refuses a file whose extension does not match its content type.
import { createDocument, saveDocx } from 'ooxml-core/docx';
import { setVbaProjectInPackage } from 'ooxml-core/opc/vba';
import { describe, expect, it } from 'vitest';
import { savedWordFileName } from './file-commands';

const PROJECT = Uint8Array.of(0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1, 1, 2, 3);

describe('Word save names', () => {
	it('names macro-free bytes .docx even when the document was opened as .docm', async () => {
		const plain = await saveDocx(createDocument());
		expect(await savedWordFileName('Report.docm', plain)).toBe('Report.docx');
		expect(await savedWordFileName('Old.doc', plain)).toBe('Old.docx');
	});

	it('names macro-enabled bytes .docm even when the document was opened as .docx', async () => {
		const { bytes } = await setVbaProjectInPackage(await saveDocx(createDocument()), PROJECT);
		expect(await savedWordFileName('Report.docx', bytes)).toBe('Report.docm');
	});

	it('keeps the name when the bytes are not a package it can read', async () => {
		expect(await savedWordFileName('Notes.docx', Uint8Array.of(1, 2, 3))).toBe('Notes.docx');
	});
});
