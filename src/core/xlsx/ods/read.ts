// Reads an OpenDocument Spreadsheet (.ods package or flat .fods) into the shared workbook model.
import { declaredEntrySize, openZip } from '../../opc/zip-limits';
import { decodeXmlBytes, parseReadOnlyXml } from '../../xml/index';
import {
	WorkbookTooLargeError,
	resolveLoadLimits,
	zipLimitsFor,
	type XlsxLoadLimits,
} from '../read/limits';
import { createWorkbook } from '../workbook';
import type { DefinedName, Workbook } from '../model';
import {
	MAX_ODS_CELLS,
	MAX_ODS_EMPTY_CELLS,
	MAX_ODS_ROW_RECORDS,
	NS,
	attr,
	child,
	is,
	isOdsMime,
	kids,
} from './odf';
import { readTable, type SheetContext } from './read-sheet';
import { createStyleBook } from './styles-read';
import { readMeta, readSettings } from './read-extras';
import { openFormulaToExcel } from './formula-read';

const LABEL = 'OpenDocument Spreadsheet';

function parsePart(bytes: Uint8Array, rootName: string, part: string, maxNodes: number): Element {
	const root = parseReadOnlyXml(decodeXmlBytes(bytes), {
		label: LABEL,
		limits: { maxNodes },
	}).documentElement;
	if (!root || root.namespaceURI !== NS.office || root.localName !== rootName)
		throw new Error(`Invalid ${LABEL} ${part}.`);
	return root;
}

/** A range such as `Data.$D$2:Data.$D$4` as an Excel reference. */
function rangeAddress(raw: string): string | undefined {
	const parts = raw.trim().split(/\s+/);
	const out: string[] = [];
	for (const part of parts) {
		const expression = openFormulaToExcel(`[${part}]`);
		if (expression === undefined) return undefined;
		out.push(expression);
	}
	return out.join(',');
}

function readNames(container: Element | undefined, workbook: Workbook, local?: number): void {
	for (const el of kids(container)) {
		if (el.namespaceURI !== NS.table) continue;
		const name = attr(el, NS.table, 'name');
		if (!name) continue;
		let formula: string | undefined;
		if (el.localName === 'named-range')
			formula = rangeAddress(attr(el, NS.table, 'cell-range-address') ?? '');
		else if (el.localName === 'named-expression') {
			const expression = attr(el, NS.table, 'expression') ?? '';
			formula = openFormulaToExcel(expression.replace(/^[A-Za-z][\w.-]*:=?/, ''));
		}
		if (formula === undefined) {
			workbook.warnings.push(`The named item "${name}" could not be converted and was skipped.`);
			continue;
		}
		const item: DefinedName = { name, formula };
		if (local !== undefined) item.localSheet = local;
		workbook.definedNames.push(item);
	}
}

/** Builds the workbook from the content root (and the styles root of a package). */
function build(
	content: Element,
	styles: Element | undefined,
	settings: Element | undefined,
	meta: Element | undefined,
	limits: Required<XlsxLoadLimits>,
): Workbook {
	const workbook = createWorkbook({ sheets: ['Sheet1'] });
	workbook.sheets = [];
	workbook.format = 'ods';
	const warned = new Set<string>();
	const ctx: SheetContext = {
		workbook,
		styles: createStyleBook(workbook, styles ? [styles, content] : [content]),
		warn: (message) => {
			if (warned.has(message)) return;
			warned.add(message);
			workbook.warnings.push(message);
		},
		budget: {
			// A repeat expands to at most as many cells as the XML element limit allows for.
			cells: Math.min(MAX_ODS_CELLS, limits.maxXmlElements),
			empty: Math.min(MAX_ODS_EMPTY_CELLS, limits.maxXmlElements),
			rows: Math.min(MAX_ODS_ROW_RECORDS, limits.maxXmlElements),
		},
	};
	const spreadsheet = child(child(content, NS.office, 'body'), NS.office, 'spreadsheet');
	if (!spreadsheet) throw new Error(`${LABEL} has no spreadsheet.`);
	// The date system: `1904-01-01` is the Mac system; LibreOffice's 1899-12-30 is Excel's own.
	const nullDate = attr(
		child(spreadsheet, NS.table, 'calculation-settings'),
		NS.table,
		'null-date',
	);
	if (nullDate?.startsWith('1904')) workbook.date1904 = true;
	for (const el of kids(spreadsheet)) {
		if (!is(el, NS.table, 'table')) continue;
		const sheet = readTable(el, workbook.sheets.length + 1, ctx);
		workbook.sheets.push(sheet);
		readNames(child(el, NS.table, 'named-expressions'), workbook, workbook.sheets.length - 1);
	}
	if (!workbook.sheets.length) throw new Error(`${LABEL} has no sheets.`);
	readNames(child(spreadsheet, NS.table, 'named-expressions'), workbook);
	if (child(spreadsheet, NS.table, 'data-pilot-tables')) ctx.warn('PivotTables were not imported.');
	if (child(spreadsheet, NS.table, 'content-validations'))
		ctx.warn('Data validation was not imported.');
	if (settings) readSettings(settings, workbook);
	if (meta) workbook.properties = { ...workbook.properties, ...readMeta(meta) };
	return workbook;
}

/** Reads an .ods package. */
export async function loadOds(
	input: Uint8Array | ArrayBuffer,
	limits: XlsxLoadLimits = {},
): Promise<Workbook> {
	const resolved = resolveLoadLimits(limits);
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const zip = await openZip(bytes, {
		...zipLimitsFor(resolved),
		label: LABEL,
		caseSensitiveNames: true,
		createOpenError: (cause) =>
			new Error(
				`Not a valid ${LABEL} package: ${cause instanceof Error ? cause.message : String(cause)}`,
				{ cause },
			),
	});
	const mime = zip.file('mimetype');
	if (!mime || declaredEntrySize(mime) > 128 || !isOdsMime((await mime.async('string')).trim()))
		throw new Error('This OpenDocument file is not a spreadsheet.');
	const part = async (name: string, root: string): Promise<Element | undefined> => {
		const entry = zip.file(name);
		if (!entry) return undefined;
		return parsePart(await entry.async('uint8array'), root, name, resolved.maxXmlElements);
	};
	const content = await part('content.xml', 'document-content');
	if (!content) throw new Error(`${LABEL} package is missing content.xml.`);
	return build(
		content,
		await part('styles.xml', 'document-styles'),
		await part('settings.xml', 'document-settings'),
		await part('meta.xml', 'document-meta'),
		resolved,
	);
}

/** Reads a flat OpenDocument Spreadsheet (`.fods`). */
export function loadFlatOds(
	input: Uint8Array | ArrayBuffer,
	limits: XlsxLoadLimits = {},
): Workbook {
	const resolved = resolveLoadLimits(limits);
	const bytes = input instanceof Uint8Array ? input : new Uint8Array(input);
	const largest = Math.min(resolved.maxInputBytes, resolved.maxPartBytes);
	if (bytes.length > largest)
		throw new WorkbookTooLargeError(
			`Flat ${LABEL} exceeds the document size limit.`,
			bytes.length > resolved.maxInputBytes ? 'maxInputBytes' : 'maxPartBytes',
			largest,
		);
	const root = parsePart(bytes, 'document', 'document', resolved.maxXmlElements);
	const mime = attr(root, NS.office, 'mimetype');
	if (mime !== undefined && !isOdsMime(mime))
		throw new Error('This OpenDocument file is not a spreadsheet.');
	return build(
		root,
		root,
		child(root, NS.office, 'settings'),
		child(root, NS.office, 'meta'),
		resolved,
	);
}
