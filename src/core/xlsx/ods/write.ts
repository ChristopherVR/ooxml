// Writes a workbook as an OpenDocument Spreadsheet (.ods): the mimetype stored first and
// uncompressed, a manifest, meta.xml, styles.xml, content.xml and a LibreOffice-style settings.xml
// for the active sheet and frozen panes.
import JSZip from 'jszip';
import { OFFICE_ZIP_DATE } from '../../opc/reproducible';
import { tokenize } from '../formula/tokenizer';
import type { Workbook } from '../model';
import { excelToOpenFormula } from './formula-write';
import { NS, ODS_MIME, esc } from './odf';
import { createStyleWriter, colorHex } from './styles-write';
import { sheetXml, type SheetWriteContext } from './write-sheet';
import { metaXml, settingsXml } from './write-extras';

const NAMESPACES = Object.entries({
	office: NS.office,
	style: NS.style,
	text: NS.text,
	table: NS.table,
	draw: NS.draw,
	fo: NS.fo,
	xlink: NS.xlink,
	dc: NS.dc,
	number: NS.number,
	svg: NS.svg,
	meta: NS.meta,
	calcext: NS.calcext,
	of: 'urn:oasis:names:tc:opendocument:xmlns:of:1.2',
})
	.map(([prefix, uri]) => `xmlns:${prefix}="${uri}"`)
	.join(' ');

const XML = '<?xml version="1.0" encoding="UTF-8"?>';

/** `Data!$A$1:$B$2` as `Data.$A$1:Data.$B$2`, for a named range; undefined for other formulas. */
function rangeAddress(formula: string): { address: string; base: string } | undefined {
	try {
		const tokens = tokenize(formula).filter((t) => t.text !== '=' || t.kind !== 'ws');
		const [only, extra] = tokens;
		if (!only || extra || only.kind !== 'ref' || !only.ref || !only.prefix || only.prefix.sheet2)
			return undefined;
		if (only.prefix.book) return undefined;
		const sheet = only.prefix.sheet;
		const sheetText = /^[A-Za-z0-9_]+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
		const refs = only.text.slice(only.prefix.text.length).split(':');
		return {
			address: refs.map((r) => `${sheetText}.${r}`).join(':'),
			base: `${sheetText}.$A$1`,
		};
	} catch {
		return undefined;
	}
}

function names(workbook: Workbook, local: number | undefined, ctx: SheetWriteContext): string {
	let out = '';
	for (const name of workbook.definedNames) {
		if (name.localSheet !== local) continue;
		if (name.hidden) continue;
		const range = rangeAddress(name.formula);
		if (range) {
			out += `<table:named-range table:name="${esc(name.name)}" table:base-cell-address="${esc(range.base)}" table:cell-range-address="${esc(range.address)}"/>`;
			continue;
		}
		const converted = excelToOpenFormula(name.formula);
		if (converted === undefined) {
			ctx.loss.add('Some defined names were not saved.');
			continue;
		}
		const sheet =
			workbook.sheets[name.localSheet ?? 0]?.name ?? workbook.sheets[0]?.name ?? 'Sheet1';
		const base = /^[A-Za-z0-9_]+$/.test(sheet) ? sheet : `'${sheet.replace(/'/g, "''")}'`;
		out += `<table:named-expression table:name="${esc(name.name)}" table:base-cell-address="${esc(`${base}.$A$1`)}" table:expression="of:=${esc(converted)}"/>`;
	}
	return out ? `<table:named-expressions>${out}</table:named-expressions>` : '';
}

export interface SaveOdsOptions {
	/** Called once with a plain-language list of what the file cannot hold. */
	onLoss?: (messages: string[]) => void;
}

/** Serializes `workbook` as an .ods package. */
export async function saveOds(
	workbook: Workbook,
	options: SaveOdsOptions = {},
): Promise<Uint8Array> {
	const styles = createStyleWriter(workbook);
	styles.use(0);
	const ctx: SheetWriteContext = { workbook, styles, auto: [], loss: new Set() };
	const normal = workbook.styles[0];
	const font = normal?.font.name ?? 'Calibri';
	let tables = '';
	workbook.sheets.forEach((sheet, index) => {
		tables += sheetXml(sheet, ctx, names(workbook, index, ctx));
	});
	const global = names(workbook, undefined, ctx);
	if (workbook.sheets.some((s) => s.drawings.length || s.tables.length || s.pivotTables?.length))
		ctx.loss.add('Charts, pictures, shapes, tables and PivotTables are not saved in .ods.');
	if (workbook.sheets.some((s) => s.conditionalFormats.length))
		ctx.loss.add('Conditional formatting is not saved in .ods.');
	if (workbook.sheets.some((s) => s.dataValidations.length))
		ctx.loss.add('Data validation is not saved in .ods.');
	const fontFaces = [font, ...styles.fonts]
		.map((f) => `<style:font-face style:name="${esc(f)}" svg:font-family="${esc(f)}"/>`)
		.join('');
	const size = normal?.font.size ?? 11;
	const color = (normal && colorHex(workbook, normal.font.color)) ?? '#000000';
	const defaultStyle = `<style:style style:name="Default" style:family="table-cell"><style:text-properties style:font-name="${esc(font)}" fo:font-size="${size}pt" fo:color="${color}"/></style:style>`;
	const content = `${XML}<office:document-content ${NAMESPACES} office:version="1.3"><office:font-face-decls>${fontFaces}</office:font-face-decls><office:automatic-styles>${styles.xml.join('')}${ctx.auto.join('')}</office:automatic-styles><office:body><office:spreadsheet>${tables}${global}</office:spreadsheet></office:body></office:document-content>`;
	const stylesPart = `${XML}<office:document-styles ${NAMESPACES} office:version="1.3"><office:font-face-decls>${fontFaces}</office:font-face-decls><office:styles>${defaultStyle}</office:styles><office:automatic-styles/><office:master-styles/></office:document-styles>`;
	const manifest = `${XML}<manifest:manifest xmlns:manifest="${NS.manifest}" manifest:version="1.3"><manifest:file-entry manifest:full-path="/" manifest:version="1.3" manifest:media-type="${ODS_MIME}"/>${[
		'content.xml',
		'styles.xml',
		'meta.xml',
		'settings.xml',
	]
		.map((p) => `<manifest:file-entry manifest:full-path="${p}" manifest:media-type="text/xml"/>`)
		.join('')}</manifest:manifest>`;
	const zip = new JSZip();
	const date = OFFICE_ZIP_DATE;
	zip.file('mimetype', ODS_MIME, { compression: 'STORE', date });
	zip.file('META-INF/manifest.xml', manifest, { date });
	zip.file('content.xml', content, { date });
	zip.file('styles.xml', stylesPart, { date });
	zip.file('meta.xml', metaXml(workbook), { date });
	zip.file('settings.xml', settingsXml(workbook), { date });
	if (ctx.loss.size) options.onLoss?.([...ctx.loss]);
	return zip.generateAsync({
		type: 'uint8array',
		compression: 'DEFLATE',
		compressionOptions: { level: 6 },
	});
}
