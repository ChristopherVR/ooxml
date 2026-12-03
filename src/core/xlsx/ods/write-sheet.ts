// One worksheet to an OpenDocument `table:table`: columns, rows, cells, merges, notes and links.
import { MAX_COL } from '../address';
import { columnWidthToPixels } from '../layout/units';
import { formatValue } from '../numfmt/format';
import { serialToDate } from '../numfmt/date';
import { isCellError, type Cell, type CellValue, type Workbook, type Worksheet } from '../model';
import { excelToOpenFormula } from './formula-write';
import { colorHex, type WrittenStyles } from './styles-write';
import { esc, pointsToCm } from './odf';

export interface SheetWriteContext {
	workbook: Workbook;
	styles: WrittenStyles;
	/** Automatic styles of columns, rows and tables (`co`, `ro`, `ta`). */
	auto: string[];
	loss: Set<string>;
	/** Style name allocators, shared by every sheet so names stay unique in the document. */
	names?: { cols: Names; rows: Names; tables: Names };
}

const MAX_MERGE_AREA = 250_000;
const cm = (n: number): string => `${Math.round(n * 1e6) / 1e6}cm`;

export class Names {
	private readonly byKey = new Map<string, string>();
	constructor(
		private readonly prefix: string,
		private readonly sink: string[],
	) {}
	get(key: string, markup: (name: string) => string): string {
		let name = this.byKey.get(key);
		if (!name) {
			name = `${this.prefix}${this.byKey.size + 1}`;
			this.byKey.set(key, name);
			this.sink.push(markup(name));
		}
		return name;
	}
}

const paragraphs = (text: string): string =>
	text
		.split('\n')
		.map(
			(line) =>
				`<text:p>${esc(line)
					.replace(/\t/g, '<text:tab/>')
					.replace(/ {2,}/g, (run) => ` <text:s text:c="${run.length - 1}"/>`)}</text:p>`,
		)
		.join('');

function dateAttr(serial: number): string | undefined {
	if (!(serial >= 1 && serial < 2958466)) return undefined;
	return serialToDate(serial).toISOString().slice(0, 19);
}

function timeAttr(fraction: number): string | undefined {
	if (!(fraction >= 0 && fraction < 1e6)) return undefined;
	const total = Math.round(fraction * 86400);
	return `PT${Math.floor(total / 3600)}H${String(Math.floor((total % 3600) / 60)).padStart(2, '0')}M${String(total % 60).padStart(2, '0')}S`;
}

function display(value: CellValue, numFmt: string, workbook: Workbook): string {
	try {
		return formatValue(value, numFmt, { date1904: workbook.date1904 }).text;
	} catch {
		return String(value ?? '');
	}
}

function cellXml(
	cell: Cell,
	styleName: string | undefined,
	kind: string,
	numFmt: string,
	extra: string,
	link: string | undefined,
	note: string,
	ctx: SheetWriteContext,
): string {
	const attrs: string[] = [];
	if (styleName) attrs.push(`table:style-name="${styleName}"`);
	const v = cell.value;
	let body = '';
	const formula = cell.formula === undefined ? undefined : excelToOpenFormula(cell.formula);
	if (cell.formula !== undefined && formula === undefined)
		ctx.loss.add('Some formulas were saved as values.');
	if (formula !== undefined) {
		attrs.push(`table:formula="of:=${esc(formula)}"`);
		if (cell.arrayRange) {
			const { start, end } = cell.arrayRange;
			attrs.push(
				`table:number-matrix-columns-spanned="${end.col - start.col + 1}"`,
				`table:number-matrix-rows-spanned="${end.row - start.row + 1}"`,
			);
		}
	}
	const asText = (text: string, value?: string): void => {
		attrs.push('office:value-type="string"');
		if (value !== undefined || formula !== undefined)
			attrs.push(`office:string-value="${esc(value ?? text)}"`);
		body = paragraphs(text);
	};
	if (typeof v === 'number' && Number.isFinite(v)) {
		const shown = display(v, numFmt, ctx.workbook);
		const date = kind === 'date' ? dateAttr(v) : undefined;
		const time = kind === 'time' ? timeAttr(v) : undefined;
		if (date) attrs.push('office:value-type="date"', `office:date-value="${date}"`);
		else if (time) attrs.push('office:value-type="time"', `office:time-value="${time}"`);
		else
			attrs.push(
				`office:value-type="${kind === 'percent' ? 'percentage' : 'float'}"`,
				`office:value="${v}"`,
			);
		body = paragraphs(shown);
	} else if (typeof v === 'boolean') {
		attrs.push('office:value-type="boolean"', `office:boolean-value="${v}"`);
		body = paragraphs(v ? 'TRUE' : 'FALSE');
	} else if (typeof v === 'string') asText(v);
	else if (isCellError(v)) {
		attrs.push('office:value-type="error"', `office:string-value="${esc(v.error)}"`);
		body = paragraphs(v.error);
	}
	if (link && body)
		body = body.replace(
			/^<text:p>(.*)<\/text:p>$/s,
			`<text:p><text:a xlink:href="${esc(link)}">$1</text:a></text:p>`,
		);
	return `<table:table-cell ${[...attrs, extra].filter(Boolean).join(' ')}>${note}${body}</table:table-cell>`.replace(
		' >',
		'>',
	);
}

const noteXml = (sheet: Worksheet, row: number, col: number): string => {
	const note = sheet.comments.find((c) => c.address.row === row && c.address.col === col);
	if (!note) return '';
	const date =
		note.date && /^\d{4}-\d\d-\d\dT[\d:]{8}/.test(note.date)
			? `<dc:date>${esc(note.date.slice(0, 19))}</dc:date>`
			: '';
	return `<office:annotation><dc:creator>${esc(note.author)}</dc:creator>${date}${note.text
		.split('\n')
		.map((line) => `<text:p>${esc(line)}</text:p>`)
		.join('')}</office:annotation>`;
};

function linkMap(sheet: Worksheet): Map<number, string> {
	const map = new Map<number, string>();
	for (const link of sheet.hyperlinks) {
		const target = link.target ?? (link.location ? `#${link.location}` : undefined);
		if (!target || /^\s*(?:javascript|vbscript|data):/i.test(target)) continue;
		const { start, end } = link.range;
		for (let r = start.row; r <= Math.min(end.row, start.row + 1000); r++)
			for (let c = start.col; c <= Math.min(end.col, start.col + 1000); c++) {
				if (sheet.rows.get(r)?.has(c)) map.set(r * (MAX_COL + 1) + c, target);
			}
	}
	return map;
}

/** The `table:table` markup of `sheet`. */
export function sheetXml(sheet: Worksheet, ctx: SheetWriteContext, local: string): string {
	ctx.names ??= {
		cols: new Names('co', ctx.auto),
		rows: new Names('ro', ctx.auto),
		tables: new Names('ta', ctx.auto),
	};
	const { cols, rows: rowsN, tables } = ctx.names;
	const tab = colorHex(ctx.workbook, sheet.tabColor);
	const tableStyle = tables.get(
		`${sheet.state}|${tab}|${sheet.view.rightToLeft}`,
		(name) =>
			`<style:style style:name="${name}" style:family="table"><style:table-properties table:display="${sheet.state === 'visible'}"${tab ? ` table:tab-color="${tab}"` : ''} style:writing-mode="${sheet.view.rightToLeft ? 'rl-tb' : 'lr-tb'}"/></style:style>`,
	);
	// Merged cells: top-left spans, the rest are covered. Huge merges are skipped.
	const spans = new Map<number, { rows: number; cols: number }>();
	const covered = new Map<number, Set<number>>();
	for (const m of sheet.merges) {
		const rows = m.end.row - m.start.row + 1;
		const width = m.end.col - m.start.col + 1;
		if (rows * width > MAX_MERGE_AREA) {
			ctx.loss.add('Very large merged cells were saved unmerged.');
			continue;
		}
		spans.set(m.start.row * (MAX_COL + 1) + m.start.col, { rows, cols: width });
		for (let r = m.start.row; r <= m.end.row; r++)
			for (let c = m.start.col; c <= m.end.col; c++) {
				if (r === m.start.row && c === m.start.col) continue;
				let set = covered.get(r);
				if (!set) covered.set(r, (set = new Set()));
				set.add(c);
			}
	}
	let lastCol = -1;
	for (const row of sheet.rows.values()) for (const c of row.keys()) lastCol = Math.max(lastCol, c);
	for (const c of sheet.columns) lastCol = Math.max(lastCol, Math.min(c.max, MAX_COL));
	const defaultPx = columnWidthToPixels(sheet.defaultColWidth ?? 9.140625);
	let out = `<table:table table:name="${esc(sheet.name)}" table:style-name="${tableStyle}">`;
	let run: { key: string; count: number; xml: (n: number) => string } | undefined;
	const flush = (): void => {
		if (run) out += run.xml(run.count);
		run = undefined;
	};
	for (let c = 0; c <= lastCol; c++) {
		const info = sheet.columns.find((i) => c >= i.min && c <= i.max);
		const px = info?.width ? columnWidthToPixels(info.width) : defaultPx;
		const hidden = info?.hidden === true;
		const styleId = info?.styleId ?? 0;
		const key = `${px}|${hidden}|${styleId}`;
		if (run?.key === key) {
			run.count++;
			continue;
		}
		flush();
		const name = cols.get(
			`${px}`,
			(n) =>
				`<style:style style:name="${n}" style:family="table-column"><style:table-column-properties style:column-width="${cm((px / 96) * 2.54)}"/></style:style>`,
		);
		const style = styleId ? ctx.styles.use(styleId).name : undefined;
		run = {
			key,
			count: 1,
			xml: (n) =>
				`<table:table-column table:style-name="${name}"${hidden ? ' table:visibility="collapse"' : ''}${n > 1 ? ` table:number-columns-repeated="${n}"` : ''}${style ? ` table:default-cell-style-name="${style}"` : ''}/>`,
		};
	}
	flush();
	if (lastCol < 0) out += '<table:table-column/>';
	const rowSet = new Set<number>([...sheet.rows.keys(), ...covered.keys()]);
	for (const [r, info] of sheet.rowInfo)
		if (info.hidden || info.height !== undefined) rowSet.add(r);
	for (const note of sheet.comments) rowSet.add(note.address.row);
	const links = linkMap(sheet);
	const rowIndexes = [...rowSet].sort((a, b) => a - b);
	let next = 0;
	for (const r of rowIndexes) {
		if (r > next)
			out += `<table:table-row${r - next > 1 ? ` table:number-rows-repeated="${r - next}"` : ''}><table:table-cell/></table:table-row>`;
		const info = sheet.rowInfo.get(r);
		const height = info?.height ?? sheet.defaultRowHeight;
		const rowStyle = rowsN.get(
			`${height}|${info?.customHeight === true}`,
			(n) =>
				`<style:style style:name="${n}" style:family="table-row"><style:table-row-properties style:row-height="${cm(pointsToCm(height))}" style:use-optimal-row-height="${info?.customHeight === true ? 'false' : 'true'}"/></style:style>`,
		);
		out += `<table:table-row table:style-name="${rowStyle}"${info?.hidden ? ' table:visibility="collapse"' : ''}>`;
		const cells = sheet.rows.get(r);
		const colSet = new Set<number>([...(cells?.keys() ?? []), ...(covered.get(r) ?? [])]);
		for (const n of sheet.comments) if (n.address.row === r) colSet.add(n.address.col);
		let c0 = 0;
		for (const c of [...colSet].sort((a, b) => a - b)) {
			if (c > c0)
				out += `<table:table-cell${c - c0 > 1 ? ` table:number-columns-repeated="${c - c0}"` : ''}/>`;
			if (covered.get(r)?.has(c)) out += '<table:covered-table-cell/>';
			else {
				const cell = cells?.get(c) ?? { value: null };
				const style = ctx.styles.use(cell.styleId);
				const span = spans.get(r * (MAX_COL + 1) + c);
				out += cellXml(
					cell,
					cell.styleId ? style.name : undefined,
					style.kind,
					style.numFmt,
					span
						? `table:number-columns-spanned="${span.cols}" table:number-rows-spanned="${span.rows}"`
						: '',
					links.get(r * (MAX_COL + 1) + c),
					noteXml(sheet, r, c),
					ctx,
				);
			}
			c0 = c + 1;
		}
		if (colSet.size === 0) out += '<table:table-cell/>';
		out += '</table:table-row>';
		next = r + 1;
	}
	if (!rowIndexes.length) out += '<table:table-row><table:table-cell/></table:table-row>';
	return `${out}${local}</table:table>`;
}
