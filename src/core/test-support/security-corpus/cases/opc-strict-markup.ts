import { strToU8, zipSync } from 'fflate';

import { loadXlsx } from '../../../xlsx/read/load';
import type { SecurityCase } from '../case';

// Every part a workbook reader reads is first scanned for Strict namespace attributes. The scan
// skipped comments, CDATA sections and processing instructions by searching from each opener to
// the end of the part for its closer, so a part of openers that never close took time growing
// with the square of their number.

const S = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PR = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** A one-sheet workbook whose sheet part ends with `tail` after its root element. */
function workbookWithSheetTail(tail: string): Uint8Array {
	const rels = (type: string, target: string) =>
		`<Relationships xmlns="${PR}"><Relationship Id="rId1" Type="${R}/${type}" Target="${target}"/></Relationships>`;
	return zipSync({
		'[Content_Types].xml': strToU8(
			'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
				'<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
				'<Default Extension="xml" ContentType="application/xml"/>' +
				'<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
				'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
		),
		'_rels/.rels': strToU8(rels('officeDocument', 'xl/workbook.xml')),
		'xl/workbook.xml': strToU8(
			`<workbook xmlns="${S}" xmlns:r="${R}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
		),
		'xl/_rels/workbook.xml.rels': strToU8(rels('worksheet', 'worksheets/sheet1.xml')),
		'xl/worksheets/sheet1.xml': strToU8(
			`<worksheet xmlns="${S}"><sheetData/></worksheet><!-- /ooxml/ -->${tail}`,
		),
	});
}

/** Loads the workbook, reporting a refusal by kind rather than by message. */
async function load(tail: string) {
	try {
		const book = await loadXlsx(workbookWithSheetTail(tail));
		return { sheets: book.sheets.length };
	} catch (error) {
		return { refused: error instanceof Error };
	}
}

export const cases: readonly SecurityCase[] = [
	{
		name: 'unclosed comments, CDATA sections and instructions are scanned in linear time',
		limits: { ms: 3_000, heapMb: 256 },
		async run() {
			const count = 60_000;
			return {
				comments: await load('<!--'.repeat(count)),
				cdata: await load('<![CDATA['.repeat(count / 2)),
				instructions: await load('<?'.repeat(count * 2)),
			};
		},
		expected: {
			comments: { refused: true },
			cdata: { refused: true },
			instructions: { refused: true },
		},
	},
];
