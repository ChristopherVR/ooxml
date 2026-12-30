import { createDocument, type Block } from '../docx/model';
import { ensureListDefinition } from '../docx/numbering-editing';
import { loadDocx } from '../docx/parse';
import { saveDocx } from '../docx/save';
import { formatAddress } from '../xlsx/address';
import { createWorkbook, validateSheetName } from '../xlsx/workbook';
import { createEditSession } from '../xlsx/edit/session';
import { saveXlsx } from '../xlsx/write/save';
import { refusedFormula, type XlsxFormulaOptions } from './xlsx-edits';

/**
 * Structured content a host (an assistant, a template, an import) turns into a new file. The
 * shapes are deliberately small: they name what Word and Excel already have a built-in style or
 * cell for, so the result is an ordinary document the editors open and change like any other.
 */
export type DocxOutlineBlock =
	| { type: 'title'; text: string }
	| { type: 'heading'; text: string; level?: 1 | 2 | 3 | undefined }
	| { type: 'paragraph'; text: string }
	| { type: 'bullets' | 'numbered'; items: readonly string[] }
	| { type: 'table'; rows: readonly (readonly string[])[] };

export interface XlsxOutlineSheet {
	name: string;
	/** Row-major cell inputs; a string starting with `=` is a formula, as typed into a cell. */
	rows: readonly (readonly (string | number | boolean | null)[])[];
}

const MAX_BLOCKS = 2000;
const MAX_TEXT = 20_000;

function text(value: unknown): string {
	if (typeof value !== 'string' || value.length > MAX_TEXT)
		throw new Error('Outline text must be a string of at most 20000 characters');
	return value;
}

/** A new Word document with styled headings, numbered or bulleted lists and native tables. */
export async function createDocxFromOutline(
	outline: readonly DocxOutlineBlock[],
): Promise<Uint8Array> {
	if (!Array.isArray(outline) || outline.length > MAX_BLOCKS)
		throw new Error(`An outline has at most ${MAX_BLOCKS} blocks`);
	// Lists add numbering definitions, which only a loaded package can write, as in the editor.
	const loaded = await loadDocx(await saveDocx(createDocument()));
	const { model } = loaded;
	const blocks: Block[] = [];
	const id = () => `p${blocks.length + 1}`;
	for (const block of outline) {
		if (block.type === 'title' || block.type === 'heading' || block.type === 'paragraph') {
			const level = block.type === 'heading' ? (block.level ?? 1) : 0;
			if (![0, 1, 2, 3].includes(level)) throw new Error('Heading levels are 1, 2 or 3');
			const style =
				block.type === 'title' ? 'Title' : block.type === 'heading' ? `Heading${level}` : undefined;
			blocks.push({
				type: 'paragraph',
				id: id(),
				...(style ? { style } : {}),
				runs: [{ text: text(block.text) }],
			});
		} else if (block.type === 'bullets' || block.type === 'numbered') {
			if (!Array.isArray(block.items) || !block.items.length)
				throw new Error('A list needs at least one item');
			const list = ensureListDefinition(
				model.numberingCatalog,
				block.type === 'bullets' ? 'bullet' : 'decimal',
			);
			model.numberingCatalog = list.catalog;
			for (const item of block.items)
				blocks.push({
					type: 'paragraph',
					id: id(),
					numbering: { numId: list.numId, level: 0 },
					runs: [{ text: text(item) }],
				});
		} else if (block.type === 'table') {
			const { rows } = block;
			const columns = rows?.[0]?.length;
			if (!Array.isArray(rows) || !columns || columns > 20 || rows.length > 200)
				throw new Error('A Word table needs 1 to 200 rows and 1 to 20 columns');
			const tableId = `t${blocks.length + 1}`;
			blocks.push({
				type: 'table',
				id: tableId,
				rowProperties: [{ header: true }],
				rows: rows.map((row, r) => {
					if (!Array.isArray(row) || row.length !== columns)
						throw new Error('Every table row needs the same number of columns');
					return row.map((value, c) => ({
						...(r === 0 ? { shadingFill: 'E5EEF8' } : {}),
						paragraphs: [
							{
								type: 'paragraph' as const,
								id: `${tableId}-r${r}c${c}p0`,
								runs: [{ text: text(value), ...(r === 0 ? { bold: true } : {}) }],
							},
						],
					}));
				}),
			});
		} else throw new Error('Unknown outline block');
	}
	if (blocks.length) model.blocks = blocks;
	return loaded.save();
}

/**
 * A new workbook with one sheet per entry, each filled from its rows starting at A1. Formulas go
 * through the same policy as edits (`options.formulas`, restricted by default). By default strings
 * behave as typed into Excel. Set `preserveTypes` to store non-formula strings as text, including
 * identifiers with leading zeroes, dates used as labels and words such as TRUE.
 */
export async function createXlsxFromSheets(
	sheets: readonly XlsxOutlineSheet[],
	options: XlsxFormulaOptions & { preserveTypes?: boolean } = {},
): Promise<Uint8Array> {
	if (!Array.isArray(sheets) || !sheets.length || sheets.length > 50)
		throw new Error('A workbook needs 1 to 50 sheets');
	const workbook = createWorkbook();
	const session = createEditSession(workbook);
	let cells = 0;
	sheets.forEach((sheet, index) => {
		const problem = validateSheetName(workbook, text(sheet.name), index === 0 ? 0 : -1);
		if (problem) throw new Error(problem);
		if (index === 0) session.renameSheet(0, sheet.name);
		else session.addSheet(sheet.name);
		const rows: XlsxOutlineSheet['rows'] = sheet.rows;
		// Hosts pass parsed JSON, so the shape is checked at run time too.
		if (!(rows instanceof Array)) throw new Error('Sheet rows must be an array');
		session.batch('Create from outline', () =>
			rows.forEach((row, r) => {
				if (!(row instanceof Array)) throw new Error('Each row must be an array');
				row.forEach((value, c) => {
					if (value === null || value === '') return;
					if (++cells > 100_000) throw new Error('A workbook outline has at most 100000 cells');
					if (!['string', 'number', 'boolean'].includes(typeof value))
						throw new Error('Cells hold text, numbers or booleans');
					const input =
						typeof value === 'boolean' ? (value ? 'TRUE' : 'FALSE') : text(String(value));
					const refused = refusedFormula(input, options);
					if (refused)
						throw new Error(
							`${sheet.name}!${formatAddress({ row: r, col: c })}: the formula was refused because ${refused}`,
						);
					if (options.preserveTypes && !input.startsWith('=')) {
						session.setCellValue(index, r, c, value);
					} else session.setCellInput(index, r, c, input);
				});
			}),
		);
	});
	// Adding a sheet selects it. Open on the first sheet shown in the draft.
	workbook.activeSheet = 0;
	return saveXlsx(workbook);
}
