// The model of the merged workbook from its entries.
import { NS } from '../../xml/index';
import { parseAddress, parseRange } from '../address';
import { putCell } from '../cells';
import type {
	Cell,
	ColumnInfo,
	Comment,
	DefinedName,
	Hyperlink,
	SlicerBook,
	Table,
	Workbook,
	Worksheet,
} from '../model';
import { internStyle } from '../styles';
import { createWorksheet } from '../workbook';
import { decodeCell, decodeColumn, decodeRow } from './codec';
import { parseRowKey, parseSpanKey } from './lines';
import { type VersionList, versionOf } from './merge-assemble';
import {
	BOOK_FIELDS,
	divideKept,
	type Entries,
	OTHER_FIELDS,
	parseKey,
	sheetKey,
	type StyleTable,
} from './merge-entries';
import { isRecord } from './schema';
import { snapshotEqual } from '../../collab/merge-values';

type IdOf = (key: string | undefined) => number | undefined;

const invalid = (key: string) => new Error(`The merged entry ${key} cannot be written.`);

function addEntry(sheet: Worksheet, key: string, value: unknown, idOf: IdOf): void {
	const { kind, name } = parseKey(key);
	switch (kind) {
		case 'cells': {
			const at = parseAddress(name);
			const { x, ...entry } = isRecord(value) ? value : {};
			const cell: Cell | undefined = decodeCell(entry, idOf);
			if (!at || !cell) throw invalid(key);
			if (isRecord(x)) Object.assign(cell, structuredClone(x));
			putCell(sheet, at.row, at.col, cell);
			return;
		}
		case 'rows': {
			const [row, info] = [parseRowKey(name), decodeRow(value, idOf)];
			if (row === undefined || !info) throw invalid(key);
			sheet.rowInfo.set(row, info);
			return;
		}
		case 'cols': {
			const span = parseSpanKey(name);
			const info = span && decodeColumn(value, span[0], span[1], idOf);
			if (!info) throw invalid(key);
			sheet.columns.push(info);
			return;
		}
		case 'merges':
			sheet.merges.push(parseRange(name)!);
			return;
		case 'notes':
			sheet.comments.push(structuredClone(value) as Comment);
			return;
		case 'tables': {
			const { query: _query, ...table } = value as Table & { query?: unknown };
			sheet.tables.push(structuredClone(table));
			return;
		}
		case 'links':
			sheet.hyperlinks.push(structuredClone(value) as Hyperlink);
			return;
		case 'props':
			Object.assign(sheet, { [name]: structuredClone(value) });
			return;
		case 'kept':
			sheet.preserved.set(name, structuredClone(value) as string[]);
			return;
		case 'ext':
			sheet.preserved.set('extLst', [...(sheet.preserved.get('extLst') ?? []), value as string]);
	}
}

/** Spans that were cut to compare the versions, joined again. */
function joinColumns(columns: ColumnInfo[]): ColumnInfo[] {
	const out: ColumnInfo[] = [];
	for (const column of [...columns].sort((a, b) => a.min - b.min)) {
		const last = out.at(-1);
		if (
			last &&
			last.max === column.min - 1 &&
			snapshotEqual({ ...last, min: 0, max: 0 }, { ...column, min: 0, max: 0 })
		)
			last.max = column.max;
		else out.push({ ...column });
	}
	return out;
}

const byPlace = (a: { row: number; col: number }, b: { row: number; col: number }) =>
	a.row - b.row || a.col - b.col;

/** Fills in what a sheet holds in parts of its own, from the version that they come from. */
function addRoles(sheet: Worksheet, id: string, versions: VersionList, merged: Entries): void {
	const from = (name: string) =>
		versionOf(versions, merged, sheetKey(id, 'role', name))?.sheets.get(id)?.sheet;
	const drawing = from('drawing');
	if (drawing) sheet.drawings = structuredClone(drawing.drawings);
	const other = from('other');
	if (!other) return;
	for (const key of OTHER_FIELDS)
		if (other[key] !== undefined) Object.assign(sheet, { [key]: structuredClone(other[key]) });
	for (const [key, list] of divideKept(other).other)
		sheet.preserved.set(key, [
			...(key === 'extLst' ? (sheet.preserved.get(key) ?? []) : []),
			...list,
		]);
}

/** The slicers of a version, which name their sheet by its place among the tabs. */
function slicersFor(
	book: SlicerBook,
	before: readonly string[],
	after: readonly string[],
): SlicerBook {
	const move = <T extends { sheet: number }>(items: readonly T[]): T[] =>
		items.map((item) => ({ ...item, sheet: after.indexOf(before[item.sheet] ?? '') }));
	const copy = structuredClone(book);
	return { ...copy, slicers: move(copy.slicers), timelines: move(copy.timelines) };
}

export function buildWorkbook(
	versions: VersionList,
	merged: Entries,
	order: readonly string[],
	styles: StyleTable,
): Workbook {
	const latest = versions[2];
	const at = (key: string) => merged.get(`book/${key}`);
	const workbook: Workbook = {
		...latest.book,
		sheets: [],
		styles: [structuredClone(at('defaultStyle') as Workbook['styles'][number])],
		namedStyles: [],
		definedNames: [],
		properties: {},
		warnings: [],
	};
	for (const key of [
		'source',
		'vba',
		'signatures',
		'slicers',
		'externalLinks',
		'richValues',
		'customTableStyles',
		'fullCalcOnLoad',
		'valuesStale',
	] as const)
		Reflect.deleteProperty(workbook, key);
	const sheets = new Map(
		order.map((id) => {
			const name = versions.map((own) => own.sheets.get(id)?.sheet.name).find(Boolean);
			return [id, createWorksheet(name ?? '', Number(id))];
		}),
	);
	const known = new Map<string, number>();
	const idOf: IdOf = (key) => {
		if (key === undefined) return undefined;
		let id = known.get(key);
		if (id === undefined) {
			const style = styles.get(key);
			if (!style) throw new Error('A merged format is missing.');
			known.set(key, (id = internStyle(workbook, structuredClone(style))));
		}
		return id || undefined;
	};
	for (const key of BOOK_FIELDS)
		if (at(key) === undefined) Reflect.deleteProperty(workbook, key);
		else Object.assign(workbook, { [key]: structuredClone(at(key)) });
	for (const [key, value] of merged) {
		const { scope, id, name } = parseKey(key);
		if (scope === 'sheet') {
			const sheet = sheets.get(id);
			if (sheet) addEntry(sheet, key, value, idOf);
		} else if (scope === 'name') {
			const localSheet = order.indexOf(id);
			if (id && localSheet < 0) continue;
			const entry = structuredClone(value) as DefinedName;
			workbook.definedNames.push(id ? { ...entry, localSheet } : entry);
		} else if (name.startsWith('properties.'))
			Object.assign(workbook.properties, {
				[name.slice('properties.'.length)]: structuredClone(value),
			});
		else if (name.startsWith('style:'))
			workbook.namedStyles.push(structuredClone(value) as Workbook['namedStyles'][number]);
	}
	for (const [id, sheet] of sheets) {
		const self = merged.get(sheetKey(id, 'self', ''));
		if (isRecord(self))
			for (const [key, field] of [
				['partName', self.part],
				['codeName', self.codeName],
				['carriedSheet', self.carriedSheet],
				['carriedKind', self.carriedKind],
			] as const)
				if (field !== undefined) Object.assign(sheet, { [key]: field });
		const extensions = sheet.preserved.get('extLst');
		addRoles(sheet, id, versions, merged);
		const all = sheet.preserved.get('extLst') ?? extensions;
		if (all?.length)
			sheet.preserved.set('extLst', [`<extLst xmlns="${NS.x}">${all.join('')}</extLst>`]);
		sheet.columns = joinColumns(sheet.columns);
		sheet.merges.sort((a, b) => byPlace(a.start, b.start));
		sheet.comments.sort((a, b) => byPlace(a.address, b.address));
		workbook.sheets.push(sheet);
	}
	const slicers = versionOf(versions, merged, 'book/slicers');
	if (at('slicers') !== undefined && slicers?.book.slicers)
		workbook.slicers = slicersFor(slicers.book.slicers, slicers.order, order);
	const links = versionOf(versions, merged, 'book/links')?.book.externalLinks;
	if (links) workbook.externalLinks = structuredClone(links);
	const rich = versionOf(versions, merged, 'book/rich')?.book.richValues;
	if (rich) workbook.richValues = rich;
	workbook.theme = structuredClone(
		(versionOf(versions, merged, 'book/theme') ?? latest).book.theme,
	);
	const active = latest.order[latest.book.activeSheet];
	const shown = order.indexOf(active ?? '');
	workbook.activeSheet =
		shown >= 0 && workbook.sheets[shown]!.state === 'visible'
			? shown
			: Math.max(
					0,
					workbook.sheets.findIndex(({ state }) => state === 'visible'),
				);
	return workbook;
}
