import { expect, it } from 'vitest';
import JSZip from 'jszip';
import { loadDocx } from '../index';
import { adaptDocumentModel } from './adapter';
import type { LayoutTable } from './input';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const cell = (text: string) =>
	`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/><w:vMerge/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

// M-114: a header table whose cells are all `continue`. Word starts the merge at the first row and
// shows and sizes its text; ooxml sized no row with it.
it('starts a vertical merge at a continue cell with nothing merged above', async () => {
	const zip = new JSZip();
	zip.file(
		'word/document.xml',
		`<w:document xmlns:w="${W}"><w:body><w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>` +
			`<w:tr>${cell('Title')}</w:tr><w:tr>${cell('')}</w:tr></w:tbl><w:p/><w:sectPr/></w:body></w:document>`,
	);
	const { model } = await loadDocx(await zip.generateAsync({ type: 'uint8array' }));
	const table = adaptDocumentModel(model).sections[0]!.blocks[0] as LayoutTable;
	expect(table.rows[0]!.cells[0]!.verticalMerge).toBe('restart');
	expect(table.rows[0]!.cells[0]!.rowSpan).toBe(2);
	expect(table.rows[1]!.cells[0]!.verticalMerge).toBe('continue');
});
