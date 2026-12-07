// Reads an Excel Binary Workbook (.xlsb, [MS-XLSB]) into the shared workbook model. The package is
// OPC like an .xlsx (and read under the same zip limits); the workbook, sheet, style, string and
// comment parts are BIFF12 records instead of XML, and each part's record count is held to the
// `maxXmlElements` limit. The result is a converted copy: saving writes .xlsx.
import { RELATIONSHIP_TYPES } from '../../opc/index';
import type { DefinedName, Workbook, Worksheet } from '../model';
import { liftPrintAreas, readProperties } from '../read/book-finish';
import { resolveLoadLimits, type XlsxLoadLimits } from '../read/limits';
import { SourceIndex, readZipParts } from '../read/package';
import { parseTheme } from '../read/theme';
import { stripFuturePrefixes } from '../read/formula-text';
import { createWorkbook, createWorksheet } from '../workbook';
import { quoteSheetName } from '../address';
import { readComments } from './comments';
import { decodeFormula, type FormulaContext } from './formula';
import { XlsbError } from './records';
import { readSheet, type SheetReport } from './sheet';
import { readSharedStrings } from './strings';
import { readStyles } from './styles';
import { isLocalXti, readBook, xtiPrefix, type XlsbBook } from './workbook';

const plural = (count: number, word: string): string => `${count} ${word}${count === 1 ? '' : 's'}`;

const list = (items: readonly string[]): string =>
	items.length < 2 ? (items[0] ?? '') : `${items.slice(0, -1).join(', ')} and ${items.at(-1)}`;

/** Sheet relationships this reader does not load, by the last segment of their type. */
const SHEET_PARTS: Readonly<Record<string, string>> = {
	drawing: 'pictures, charts and shapes',
	table: 'tables (their cells are kept)',
	pivotTable: 'PivotTables',
	oleObject: 'embedded objects',
	ctrlProp: 'form controls',
	control: 'ActiveX controls',
	slicer: 'slicers',
	timeline: 'timelines',
	queryTable: 'query tables',
	threadedComment: 'threaded comments',
};

/** Workbook relationships this reader does not load. */
const BOOK_PARTS: Readonly<Record<string, string>> = {
	vbaProject: 'VBA macros',
	externalLink: 'links to other workbooks',
	connections: 'data connections',
	customXml: 'custom XML data',
	slicerCache: 'slicers',
	timelineCache: 'timelines',
};

const kind = (type: string): string => type.slice(type.lastIndexOf('/') + 1);

/** The formula context of one sheet (`-1` for defined names). */
function formulaContext(book: XlsbBook, sheet: number): FormulaContext {
	const nameText = (index: number): string | undefined => {
		const entry = book.names[index - 1];
		if (!entry) return undefined;
		const name = entry.builtin ? `_xlnm.${entry.name}` : entry.name;
		if (entry.sheet === undefined || entry.sheet === sheet) return name;
		const owner = book.sheets[entry.sheet]?.name;
		return owner === undefined ? undefined : `${quoteSheetName(owner)}!${name}`;
	};
	return {
		sheetPrefix: (ixti) => xtiPrefix(book, ixti),
		name: nameText,
		nameX: (ixti, index) => (isLocalXti(book, ixti) ? nameText(index) : undefined),
	};
}

export async function loadXlsb(
	input: Uint8Array | ArrayBuffer,
	limits: XlsxLoadLimits = {},
): Promise<Workbook> {
	const resolved = resolveLoadLimits(limits);
	const max = resolved.maxXmlElements;
	const parts = await readZipParts(input, resolved);
	const source = new SourceIndex(parts);
	const bookPart = source.workbookPart();
	const bookBytes = bookPart && /\.bin$/i.test(bookPart) ? source.bytes(bookPart) : undefined;
	if (!bookPart || !bookBytes)
		throw new XlsbError('This file is not an Excel Binary Workbook (.xlsb).', 'not-xlsb');
	const book = readBook(bookBytes, bookPart, max);
	const warnings: string[] = [
		'Opened an Excel Binary Workbook (.xlsb) as a converted copy; saving writes .xlsx.',
	];
	const warn = (message: string) => {
		if (!warnings.includes(message)) warnings.push(message);
	};
	const partOf = (type: string) => source.targetOfType(bookPart, type);
	const stylesPart = partOf(RELATIONSHIP_TYPES.styles);
	const styles = readStyles(
		stylesPart ? source.bytes(stylesPart) : undefined,
		stylesPart ?? '',
		max,
		warn,
	);
	const stringsPart = partOf(RELATIONSHIP_TYPES.sharedStrings);
	const strings = readSharedStrings(
		stringsPart ? source.bytes(stringsPart) : undefined,
		stringsPart ?? '',
		max,
		styles.fonts,
	);
	const themePart = partOf(RELATIONSHIP_TYPES.theme);
	const styleOf = (xf: number) => styles.xfMap[xf] ?? 0;

	const workbook = createWorkbook();
	workbook.format = 'xlsb';
	workbook.styles = styles.styles;
	workbook.namedStyles = styles.namedStyles;
	workbook.theme = parseTheme(themePart ? source.text(themePart) : undefined);
	workbook.date1904 = book.date1904;
	workbook.warnings = warnings;
	if (book.calcMode) workbook.calcMode = book.calcMode;
	if (book.iterate) workbook.iterate = book.iterate;
	if (book.fullCalcOnLoad) workbook.fullCalcOnLoad = true;
	if (book.refMode) workbook.refMode = book.refMode;
	const protection = book.protection;
	if (protection?.structureLocked) {
		workbook.structureLocked = true;
		if (protection.passwordHash) workbook.workbookPasswordHash = protection.passwordHash;
		if (protection.modernHash) workbook.workbookModernHash = protection.modernHash;
	}

	const rels = source.rels(bookPart);
	const sheetIndex = new Map<number, number>();
	const sheets: Worksheet[] = [];
	const reports: { name: string; report: SheetReport }[] = [];
	book.sheets.forEach((entry, index) => {
		const rel = entry.relId === undefined ? undefined : rels.get(entry.relId);
		const target = rel && source.target(bookPart, rel);
		const bytes = target && source.bytes(target);
		if (rel?.type !== RELATIONSHIP_TYPES.worksheet || !bytes || !/\.bin$/i.test(target ?? '')) {
			const what = rel ? kind(rel.type).replace(/^xl/, '').toLowerCase() : 'sheet';
			warn(`Skipped the ${what} "${entry.name}": only worksheets are imported from .xlsb.`);
			return;
		}
		const sheetRels = source.rels(target);
		const { sheet, report } = readSheet(bytes, entry.name, sheets.length + 1, {
			part: target,
			maxRecords: max,
			strings,
			fonts: styles.fonts,
			styleOf,
			formulas: formulaContext(book, index),
			relTarget: (id) => {
				const link = sheetRels.get(id);
				return link?.type === RELATIONSHIP_TYPES.hyperlink ? link.target : undefined;
			},
		});
		sheet.state = entry.state;
		for (const link of sheetRels.values()) {
			const what = SHEET_PARTS[kind(link.type)];
			if (what) report.unsupported.add(what);
			if (link.type !== RELATIONSHIP_TYPES.comments) continue;
			const part = source.target(target, link);
			const comments = part && source.bytes(part);
			if (comments) sheet.comments = readComments(comments, part, max);
		}
		sheetIndex.set(index, sheets.length);
		sheets.push(sheet);
		reports.push({ name: entry.name, report });
	});
	if (!sheets.length) {
		sheets.push(createWorksheet('Sheet1', 1));
		warn('The .xlsb file has no worksheets; an empty sheet was added.');
	}
	workbook.sheets = sheets;
	workbook.activeSheet = sheetIndex.get(book.activeTab) ?? 0;
	workbook.definedNames = readNames(book, sheetIndex, warn);
	workbook.properties = readProperties(
		textOf(source, source.targetOfType('', RELATIONSHIP_TYPES.coreProperties)),
		textOf(source, source.targetOfType('', RELATIONSHIP_TYPES.extendedProperties)),
		textOf(source, source.targetOfType('', RELATIONSHIP_TYPES.customProperties)),
		warn,
	);
	liftPrintAreas(workbook);
	report(reports, warn);
	const bookParts = new Set<string>();
	for (const rel of rels.values()) {
		const what = BOOK_PARTS[kind(rel.type)];
		if (what) bookParts.add(what);
	}
	if (bookParts.size)
		warn(
			`The .xlsb file contains ${list([...bookParts])}, which the import does not load; they are dropped on save.`,
		);
	return workbook;
}

const textOf = (source: SourceIndex, part: string | undefined) =>
	part ? source.text(part) : undefined;

/** Defined names, their formulas decoded; `_xlfn.` function names are internal and skipped. */
function readNames(
	book: XlsbBook,
	sheetIndex: ReadonlyMap<number, number>,
	warn: (message: string) => void,
): DefinedName[] {
	const names: DefinedName[] = [];
	const context = formulaContext(book, -1);
	let skipped = 0;
	for (const entry of book.names) {
		if (entry.function && entry.name.startsWith('_xlfn.')) continue;
		const local = entry.sheet === undefined ? undefined : sheetIndex.get(entry.sheet);
		const text = decodeFormula(entry.rgce, entry.extra, context);
		if (text === undefined || (entry.sheet !== undefined && local === undefined)) {
			skipped++;
			continue;
		}
		const name: DefinedName = {
			name: entry.builtin ? `_xlnm.${entry.name}` : entry.name,
			formula: stripFuturePrefixes(text),
		};
		if (local !== undefined) name.localSheet = local;
		if (entry.hidden) name.hidden = true;
		if (entry.comment) name.comment = entry.comment;
		names.push(name);
	}
	if (skipped)
		warn(
			`${plural(skipped, 'defined name')} could not be decoded from the .xlsb file and ${skipped === 1 ? 'was' : 'were'} skipped.`,
		);
	return names;
}

/** One warning per kind of loss, naming the sheets for features the model does not get. */
function report(
	reports: readonly { name: string; report: SheetReport }[],
	warn: (message: string) => void,
): void {
	let undecoded = 0;
	let missing = 0;
	let phonetic = false;
	for (const { name, report } of reports) {
		undecoded += report.undecodedFormulas;
		missing += report.missingStrings;
		phonetic ||= report.phonetic;
		if (report.unsupported.size)
			warn(
				`Sheet "${name}" has ${list([...report.unsupported])} that the .xlsb import does not load; they are not shown and are dropped on save.`,
			);
	}
	if (undecoded)
		warn(
			`${plural(undecoded, 'formula')} could not be decoded from the .xlsb file (for example references to tables or other workbooks) and ${undecoded === 1 ? 'is' : 'are'} kept as cached values.`,
		);
	if (missing) warn(`${plural(missing, 'cell')} refer to a missing shared string and are empty.`);
	if (phonetic) warn('Phonetic guides (furigana) in the .xlsb file are not imported.');
}
