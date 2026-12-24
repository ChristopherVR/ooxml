// One version of a workbook as a flat list of entries (a cell, a row, a rule, a drawing layer...),
// each under a key that is the same in every version. The merge decides entry by entry, and a
// choice names the entries it is about.
//   sheet/<id>/<kind>/<name>   what belongs to a sheet
//   name/<sheet id or none>/<name>   a defined name
//   book/<name>   what belongs to the workbook
import { elements, parseXml } from '../../xml/index';
import { formatAddress, formatRange } from '../address';
import type { CellStyle, Table, Worksheet } from '../model';
import { SNAPSHOT_ELEMENTS, snapshotKey } from '../read/worksheet';
import { selfContainedXml } from '../read/xml-util';
import { encodeCell, encodeLine } from './codec';
import { rowKey, spanKey } from './lines';
import type { MergePackage } from './merge-package';
import type { MergeVersion, Versions } from './merge-prepare';
import { bookRoles, type Role, roleDigest, type SheetRoles, sheetRoles } from './merge-roles';
import { stylesPart } from './merge-styles';
import { sharedStyleKey } from './styles';

export type Entries = Map<string, unknown>;

/** A version, what it holds and the parts behind it. */
export interface VersionEntries extends MergeVersion {
	entries: Entries;
	/** Sheet ids in tab order. */
	order: string[];
	sheets: Map<string, { sheet: Worksheet; roles: SheetRoles }>;
	bookRoles: Map<string, Role>;
}
/** The formats of all versions by the key that cells name them with. */
export type StyleTable = Map<string, CellStyle>;

export const sheetKey = (id: string, kind: string, name: string) => `sheet/${id}/${kind}/${name}`;
/** The parts of a key; a name can hold slashes itself. */
export function parseKey(key: string): { scope: string; id: string; kind: string; name: string } {
	const [scope = '', id = '', kind = '', ...rest] = key.split('/');
	if (scope === 'sheet') return { scope, id, kind, name: rest.join('/') };
	if (scope === 'name') return { scope, id, kind: 'name', name: [kind, ...rest].join('/') };
	return { scope, id: '', kind: 'book', name: key.slice('book/'.length) };
}

const CELL_FIELDS = new Set([
	'value',
	'formula',
	'arrayRange',
	'styleId',
	'richText',
	'phonetic',
	'dynamicArray',
	'legacyFormula',
	'spillAnchor',
]);
/** Fields of a sheet that have entries of their own, or come with a group of parts. */
const DRAWING_FIELDS = ['drawings'] as const;
export const OTHER_FIELDS = [
	'pivotTables',
	'odsReports',
	'carriedPivots',
	'keptRules',
	'headerFooterImages',
	'backgroundPicture',
	'namedSheetViews',
	'activeNamedView',
] as const;
const OWN_FIELDS = new Set<string>([
	...DRAWING_FIELDS,
	...OTHER_FIELDS,
	'name',
	'sheetId',
	'partName',
	'codeName',
	'carriedSheet',
	'carriedKind',
	'rows',
	'rowInfo',
	'columns',
	'merges',
	'comments',
	'tables',
	'hyperlinks',
	'preserved',
	'sourceShifts',
	'namedViewsChanged',
]);
/** Settings of the workbook that the model holds. */
export const BOOK_FIELDS = [
	'codeName',
	'date1904',
	'oleSize',
	'customViews',
	'structureLocked',
	'workbookPasswordHash',
	'workbookModernHash',
	'calcMode',
	'refMode',
	'iterate',
] as const;
/** Facts about the file that each save writes anew. */
const DERIVED_PROPERTIES = new Set(['headingPairs', 'titlesOfParts']);
const SNAPSHOTS = new Set<string>(SNAPSHOT_ELEMENTS.map(snapshotKey));
const RELATED = /\b[\w.-]+:(?:id|embed|link|pict)="/u;
const SLICER_LISTS = /<(?:\w+:)?(?:slicerList|timelineRefs|slicerCaches|timelineCacheRefs)\b/u;

/** The extensions of an extension list, each under its own uri. */
function* extensions(xml: string): Generator<[uri: string, xml: string]> {
	const seen = new Map<string, number>();
	for (const ext of elements(parseXml(xml).documentElement)) {
		const uri = ext.getAttribute('uri') ?? '';
		const count = seen.get(uri) ?? 0;
		seen.set(uri, count + 1);
		yield [count ? `${uri}#${count}` : uri, selfContainedXml(ext)];
	}
}

/** What a sheet keeps as markup, apart from what comes with its groups of parts. */
export function divideKept(sheet: Worksheet) {
	const own = new Map<string, unknown>();
	const other = new Map<string, string[]>();
	for (const [key, list] of sheet.preserved) {
		if (key === 'extLst') {
			for (const [uri, xml] of list.flatMap((item) => [...extensions(item)]))
				if (SLICER_LISTS.test(xml)) other.set('extLst', [...(other.get('extLst') ?? []), xml]);
				else own.set(`ext/${uri}`, xml);
		} else if (SNAPSHOTS.has(key)) own.set(`kept/${key}`, list);
		else if (key.startsWith('source:') || list.some((xml) => RELATED.test(xml)))
			other.set(key, list);
		else own.set(`kept/${key}`, list);
	}
	return { own, other };
}

/** Column spans of all versions, cut where any of them has a border. */
function columnCuts(sheets: readonly (Worksheet | undefined)[]): number[] {
	const cuts = sheets.flatMap((sheet) =>
		(sheet?.columns ?? []).flatMap(({ min, max }) => [min, max + 1]),
	);
	return [...new Set(cuts)].sort((a, b) => a - b);
}

function sheetEntries(
	version: VersionEntries,
	id: string,
	keyOf: (styleId: number | undefined) => string | undefined,
	cuts: readonly number[],
): void {
	const { entries, own } = version;
	const { sheet, roles } = version.sheets.get(id)!;
	const set = (kind: string, name: string, value: unknown) => {
		if (value !== undefined) entries.set(sheetKey(id, kind, name), value);
	};
	const { other, own: kept } = divideKept(sheet);
	set('self', '', {
		part: sheet.partName,
		codeName: sheet.codeName,
		carriedSheet: sheet.carriedSheet,
		carriedKind: sheet.carriedKind,
		// A chart, dialog or macro sheet is kept as it is.
		...(sheet.carriedSheet && {
			content: sheet.partName && overlapDigest(own, sheet.partName, roles.other),
		}),
	});
	for (const [row, cells] of sheet.rows)
		for (const [col, cell] of cells) {
			const entry = encodeCell(cell, keyOf);
			const extra = Object.entries(cell).filter(([key]) => !CELL_FIELDS.has(key));
			if (!entry && !extra.length) continue;
			const { v: _value, t: _type, ...rest } = entry ?? {};
			// The result of a formula is not an edit; it is calculated again after the merge.
			set('cells', formatAddress({ row, col }), {
				...(rest.f === undefined ? entry : rest),
				...(extra.length && { x: Object.fromEntries(extra) }),
			});
		}
	for (const [row, info] of sheet.rowInfo) set('rows', rowKey(row), encodeLine(info, keyOf));
	for (const info of sheet.columns) {
		const line = encodeLine(info, keyOf, true);
		const inside = cuts.filter((cut) => cut > info.min && cut <= info.max);
		[info.min, ...inside].forEach((min, at) =>
			set('cols', spanKey(min, (inside[at] ?? info.max + 1) - 1), line),
		);
	}
	for (const range of sheet.merges) set('merges', formatRange(range), true);
	for (const note of sheet.comments) set('notes', formatAddress(note.address), note);
	for (const table of sheet.tables) set('tables', String(table.id), tableEntry(own, table));
	for (const [at, link] of sheet.hyperlinks.entries()) {
		const range = formatRange(link.range);
		set('links', entries.has(sheetKey(id, 'links', range)) ? `${range}#${at}` : range, link);
	}
	for (const [key, value] of Object.entries(sheet))
		if (!OWN_FIELDS.has(key)) set('props', key, value);
	for (const [key, value] of kept) entries.set(`sheet/${id}/${key}`, value);
	const owner = sheet.partName ?? '';
	set('role', 'print', roleDigest(own, owner, roles.print));
	set('role', 'drawing', roleDigest(own, owner, roles.drawing));
	set(
		'role',
		'other',
		roleDigest(
			own,
			owner,
			roles.other,
			[[...other].filter(([key]) => key !== 'source:pivotTables')].filter((list) => list.length),
		),
	);
}

const overlapDigest = (own: MergePackage, part: string, role: Role) =>
	roleDigest(own, part, role, [own.raw(part)]);

/** A table with a digest of what its part relates to, such as a query. */
function tableEntry(own: MergePackage, table: Table) {
	const part = table.partName;
	if (!part || !own.parts.has(part)) return table;
	const query = [...own.targets(part)].map(({ part: target }) => [target, own.raw(target)]);
	return query.length ? { ...table, query } : table;
}

const attributesOf = (own: MergePackage, local: string, skip: readonly string[]) => {
	const node = bookChild(own, local);
	if (!node) return undefined;
	const list = Array.from(node.attributes)
		.filter(({ name }) => !name.includes(':') && name !== 'xmlns' && !skip.includes(name))
		.map(({ name, value }) => [name, value]);
	return list.length ? Object.fromEntries(list) : undefined;
};
const roots = new WeakMap<MergePackage, ReturnType<typeof elements>>();
function bookChild(own: MergePackage, local: string) {
	let children = roots.get(own);
	if (!children) {
		children = elements(parseXml(own.source.text(own.main) ?? '').documentElement);
		roots.set(own, children);
	}
	return children.find((node) => node.localName === local);
}

/** Attributes of the workbook part that the model holds or a save sets. */
export const BOOK_ATTRIBUTES: Record<string, readonly string[]> = {
	workbookPr: ['date1904', 'codeName'],
	calcPr: [
		'calcId',
		'calcMode',
		'refMode',
		'iterate',
		'iterateCount',
		'iterateDelta',
		'fullCalcOnLoad',
	],
	workbookProtection: [
		'lockStructure',
		'workbookPassword',
		'workbookAlgorithmName',
		'workbookHashValue',
		'workbookSaltValue',
		'workbookSpinCount',
	],
};
/** Children of the workbook part that a save copies. */
export const BOOK_CHILDREN = [
	'fileVersion',
	'fileSharing',
	'bookViews',
	'functionGroups',
	'smartTagPr',
	'smartTagTypes',
	'webPublishing',
	'fileRecoveryPr',
	'webPublishObjects',
] as const;

function bookEntries(version: VersionEntries): void {
	const { book, own, entries, order } = version;
	const set = (name: string, value: unknown) => {
		if (value !== undefined) entries.set(`book/${name}`, value);
	};
	for (const key of BOOK_FIELDS) set(key, book[key]);
	for (const [key, value] of Object.entries(book.properties))
		if (!DERIVED_PROPERTIES.has(key)) set(`properties.${key}`, value);
	set('defaultStyle', book.styles[0]);
	for (const style of book.namedStyles) set(`style:${style.name}`, style);
	for (const local of Object.keys(BOOK_ATTRIBUTES))
		set(`xml:${local}`, attributesOf(own, local, BOOK_ATTRIBUTES[local]!));
	for (const local of BOOK_CHILDREN) {
		const node = bookChild(own, local);
		if (node) set(`xml:${local}`, selfContainedXml(node));
	}
	const list = bookChild(own, 'extLst');
	for (const [uri, xml] of list ? extensions(selfContainedXml(list)) : [])
		// The lists of slicers come with the slicers themselves.
		if (!SLICER_LISTS.test(xml)) set(`ext:${uri}`, xml);
	for (const [key, role] of version.bookRoles)
		set(key, roleDigest(own, key === 'ribbon' || key.startsWith('root:') ? '' : own.main, role));
	const part = stylesPart(own);
	const styles = part && own.source.text(part);
	const styleChildren = styles ? elements(parseXml(styles).documentElement) : [];
	const tableStyles = styleChildren.find((node) => node.localName === 'tableStyles');
	for (const name of ['defaultTableStyle', 'defaultPivotStyle'])
		set(`tableStyles:${name}`, tableStyles?.getAttribute(name) ?? undefined);
	for (const node of tableStyles ? elements(tableStyles) : [])
		set(`tableStyle:${node.getAttribute('name') ?? ''}`, selfContainedXml(node));
	const child = (local: string) => {
		const node = styleChildren.find((item) => item.localName === local);
		return node ? selfContainedXml(node) : undefined;
	};
	set('styles:colors', child('colors'));
	const styleExtensions = child('extLst');
	for (const [uri, xml] of styleExtensions ? extensions(styleExtensions) : [])
		set(`styles:ext:${uri}`, xml);
	for (const { localSheet, ...name } of book.definedNames) {
		const scope = localSheet === undefined ? '' : order[localSheet];
		if (scope !== undefined) entries.set(`name/${scope}/${name.name.toLowerCase()}`, name);
	}
}

/** Reads all versions; cells of all of them name a format by the same key. */
export function readEntries(versions: Versions): {
	versions: readonly [VersionEntries, VersionEntries, VersionEntries];
	styles: StyleTable;
} {
	const styles: StyleTable = new Map();
	const read = versions.map(({ book, own }): VersionEntries => {
		const order = book.sheets.map(({ sheetId }) => String(sheetId));
		return {
			book,
			own,
			order,
			entries: new Map(),
			sheets: new Map(
				book.sheets.map((sheet, at) => [order[at]!, { sheet, roles: sheetRoles(own, sheet) }]),
			),
			bookRoles: bookRoles(own),
		};
	}) as unknown as readonly [VersionEntries, VersionEntries, VersionEntries];
	const cuts = new Map(
		[...new Set(read.flatMap(({ order }) => order))].map((id) => [
			id,
			columnCuts(read.map(({ sheets }) => sheets.get(id)?.sheet)),
		]),
	);
	for (const version of read) {
		const keys = version.book.styles.map((style) => {
			const key = sharedStyleKey(style);
			if (!styles.has(key)) styles.set(key, style);
			return key;
		});
		// A cell with the default format follows the default of the merged workbook.
		const keyOf = (id = 0) => (keys[id] === keys[0] ? undefined : keys[id]);
		for (const id of version.order) sheetEntries(version, id, keyOf, cuts.get(id)!);
		bookEntries(version);
	}
	return { versions: read, styles };
}

/** The first sheet of any version with this id, for its name. */
export const sheetName = (versions: readonly VersionEntries[], id: string): string =>
	versions.map(({ sheets }) => sheets.get(id)?.sheet.name).find((name) => name !== undefined) ?? '';
