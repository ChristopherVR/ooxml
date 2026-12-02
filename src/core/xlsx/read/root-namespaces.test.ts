// The light reader of worksheet `<sheetData>` and of the shared strings resolves names through
// the namespaces declared on the part's root. Those were matched in the start tag's text, so a
// declaration whose value the DOM parser reads differently (a character reference such as
// `ma&#105;n`), or a value that only looks like a declaration, resolved no element: every shared
// string, or every row, was skipped without an error, and a save then lost them. The start tag is
// read attribute by attribute, and anything the DOM would read differently sends the part to the
// DOM parser.
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { describe, expect, it } from 'vitest';
import { putCell } from '../cells';
import { createWorkbook } from '../workbook';
import { saveXlsx } from '../write/index';
import { loadXlsx } from './index';
import { readXlsxRows } from './rows';

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const ESCAPED = 'http://schemas.openxmlformats.org/spreadsheetml/2006/ma&#105;n';
const SST = 'xl/sharedStrings.xml';
const SHEET = 'xl/worksheets/sheet1.xml';

let template: Record<string, Uint8Array> | undefined;
/** A saved one-sheet workbook holding the shared string `kept` in A1. */
async function saved(): Promise<Record<string, Uint8Array>> {
	if (!template) {
		const wb = createWorkbook({ sheets: ['S'] });
		putCell(wb.sheets[0]!, 0, 0, { value: 'kept' });
		template = unzipSync(await saveXlsx(wb));
	}
	expect(template[SST]).toBeDefined();
	return template;
}

/** The saved workbook with `edit` applied to the text of `part`. */
async function file(part: string, edit: (xml: string) => string): Promise<Uint8Array> {
	const parts = await saved();
	const xml = strFromU8(parts[part]!);
	const changed = edit(xml);
	expect(changed).not.toBe(xml);
	return zipSync({ ...parts, [part]: strToU8(changed) });
}

/** `xml` with the default namespace declaration on its root replaced by `declarations`. */
const root = (declarations: string) => (xml: string) => xml.replace(`xmlns="${NS}"`, declarations);

async function a1(bytes: Uint8Array) {
	const wb = await loadXlsx(bytes);
	return { value: wb.sheets[0]!.rows.get(0)?.get(0)?.value, warnings: wb.warnings ?? [] };
}

async function streamed(bytes: Uint8Array) {
	const values: unknown[] = [];
	for await (const row of readXlsxRows(bytes)) values.push(row.cells[0]?.value);
	return values;
}

it.each(['', ' xmlns:aux="urn:example"'])(
	'preserves explicitly formatted blank cells on save with row attributes %j',
	async (extra) => {
		const bytes = await file(SHEET, (xml) =>
			xml.replace(
				'</sheetData>',
				`<row r="2"${extra}><c r="F2" s="0"/><c r="G2"/></row></sheetData>`,
			),
		);
		const workbook = await loadXlsx(bytes);
		expect(workbook.sheets[0]!.rows.get(1)?.get(5)).toEqual({ value: null, styleId: 0 });
		expect(workbook.sheets[0]!.rows.get(1)?.has(6)).toBe(false);
		expect(await streamed(bytes)).toEqual(['kept']);
		const saved = unzipSync(await saveXlsx(workbook));
		expect(strFromU8(saved[SHEET]!)).toContain('<c r="F2" s="0"/>');
	},
);

describe('root namespaces are read as the DOM parser reads them', () => {
	it('reads and edits Strict workbooks without converting their package namespaces', async () => {
		const strict = 'http://purl.oclc.org/ooxml/spreadsheetml/main';
		const rels = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
		const strictRels = 'http://purl.oclc.org/ooxml/officeDocument/relationships';
		const parts = { ...(await saved()) };
		for (const [name, bytes] of Object.entries(parts)) {
			parts[name] = strToU8(strFromU8(bytes).replaceAll(NS, strict).replaceAll(rels, strictRels));
		}
		parts[SST] = strToU8(strFromU8(parts[SST]!).replace('>kept<', `>${NS}<`));
		const bytes = zipSync(parts);
		const workbook = await loadXlsx(bytes);
		expect(workbook.sheets[0]!.rows.get(0)?.get(0)?.value).toBe(NS);
		expect(await streamed(bytes)).toEqual([NS]);

		putCell(workbook.sheets[0]!, 0, 1, { value: 6, formula: '2*3' });
		workbook.sheets[0]!.comments.push({
			address: { row: 0, col: 0 },
			author: 'Author',
			text: 'Note retained',
		});
		const edited = await saveXlsx(workbook);
		const output = unzipSync(edited);
		expect(strFromU8(output['xl/workbook.xml']!)).toContain(`xmlns="${strict}"`);
		expect(strFromU8(output['xl/workbook.xml']!)).toContain('conformance="strict"');
		expect(strFromU8(output['_rels/.rels']!)).toContain(`Type="${strictRels}/officeDocument"`);
		expect(strFromU8(output[SHEET]!)).toContain(`xmlns="${strict}"`);
		expect(strFromU8(output['xl/worksheets/_rels/sheet1.xml.rels']!)).toContain(
			`Type="${rels}/vmlDrawing"`,
		);
		const reopened = await loadXlsx(edited);
		expect(reopened.sheets[0]!.comments[0]?.text).toBe('Note retained');
		expect(reopened.sheets[0]!.rows.get(0)?.get(0)?.value).toBe(NS);
		expect(reopened.sheets[0]!.rows.get(0)?.get(1)).toMatchObject({ value: 6, formula: '2*3' });
	});

	it.each([
		['a character reference in the default namespace', `xmlns="${ESCAPED}"`],
		['a value that looks like a declaration', `xmlns="${NS}" a=" xmlns='urn:x'"`],
	])('shared strings: %s keeps the strings', async (_name, declarations) => {
		const bytes = await file(SST, root(declarations));
		expect(await a1(bytes)).toEqual({ value: 'kept', warnings: [] });
	});

	it('shared strings: a prefixed namespace with a character reference keeps the strings', async () => {
		const bytes = await file(SST, (xml) =>
			root(`xmlns:x="${ESCAPED}"`)(xml).replace(/<(\/?)(sst|si|t)([\s>])/g, '<$1x:$2$3'),
		);
		expect(await a1(bytes)).toEqual({ value: 'kept', warnings: [] });
	});

	it.each([
		['a character reference in the default namespace', `xmlns="${ESCAPED}"`],
		['a value that looks like a declaration', `xmlns="${NS}" a=" xmlns='urn:x'"`],
	])('worksheet: %s keeps the rows', async (_name, declarations) => {
		const bytes = await file(SHEET, root(declarations));
		expect(await a1(bytes)).toEqual({ value: 'kept', warnings: [] });
		expect(await streamed(bytes)).toEqual(['kept']);
	});

	it('a namespace that differs after normalization is not taken as the main one', async () => {
		// A tab in an attribute value reads as a space, so this is not the spreadsheet namespace for
		// the DOM parser either: both readers resolve no `si`.
		const bytes = await file(SST, root(`xmlns="${NS}\t"`));
		const loaded = await a1(bytes);
		expect(loaded.value).toBeUndefined();
	});

	it('a long run of spaces in the root start tag is read in linear time', async () => {
		// The root is trimmed with trimEnd: a `\s*$` pattern retried from every space of the run, about
		// 5.8 s for these 200 sheets against 0.13 s (Bun, one run).
		const wb = createWorkbook({ sheets: Array.from({ length: 200 }, (_, i) => `S${i}`) });
		for (const sheet of wb.sheets) putCell(sheet, 0, 0, { value: 'kept' });
		const parts = unzipSync(await saveXlsx(wb));
		const pad = ' '.repeat(6500);
		for (const name of Object.keys(parts)) {
			if (!/^xl\/worksheets\/sheet\d+\.xml$/.test(name)) continue;
			parts[name] = strToU8(strFromU8(parts[name]!).replace('<worksheet ', `<worksheet${pad} `));
		}
		const started = performance.now();
		const back = await loadXlsx(zipSync(parts));
		expect(performance.now() - started).toBeLessThan(2000);
		expect(back.sheets[199]!.rows.get(0)?.get(0)?.value).toBe('kept');
	});

	it('plain parts still take the light reader and load the same', async () => {
		expect(await a1(zipSync(await saved()))).toEqual({ value: 'kept', warnings: [] });
	});
});
