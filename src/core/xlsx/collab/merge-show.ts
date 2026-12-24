// Where an overlap is and what each version has there, for the person who chooses.
import { jsonEntries } from '../../collab/merge-overlaps';
import type { MergeOverlapStep, OverlapContent } from '../../text/merge-overlap';
import { quoteSheetName } from '../address';
import type { DrawingObject } from '../model';
import { parseKey, sheetName, type StyleTable, type VersionEntries } from './merge-entries';
import { type ThreeEntries, valuesAt } from './merge-walk';
import { isRecord } from './schema';

type Step = MergeOverlapStep;

const PROPERTY_KIND: Record<string, Step['kind']> = {
	autoFilter: 'filter',
	sortState: 'filter',
	'source:autoFilter': 'filter',
	conditionalFormats: 'conditionalFormatting',
	dataValidations: 'validation',
};
const PROPERTY_NAME: Record<string, string> = {
	pageSetup: 'page setup',
	printOptions: 'page setup',
	'source:pageMargins': 'page setup',
	'source:pageSetup': 'page setup',
	'source:headerFooter': 'page setup',
	rowBreaks: 'page breaks',
	colBreaks: 'page breaks',
	protection: 'protection',
	'source:sheetProtection': 'protection',
	protectedRanges: 'protection',
	state: 'visibility',
	tabColor: 'tab color',
	'source:sheetPr': 'tab color',
	defaultRowHeight: 'default size',
	defaultColWidth: 'default size',
	format: 'default size',
	'source:sheetFormatPr': 'default size',
	view: 'view',
	customViews: 'custom views',
	scenarios: 'scenarios',
	dataTables: 'data tables',
	structureLocked: 'protection',
	workbookPasswordHash: 'protection',
	workbookModernHash: 'protection',
	'xml:workbookProtection': 'protection',
	calcMode: 'calculation',
	iterate: 'calculation',
	'xml:calcPr': 'calculation',
	date1904: 'date system',
	order: 'sheet order',
	theme: 'theme',
	'styles:colors': 'colors',
};

const DRAWING_KIND: Partial<Record<DrawingObject['kind'], Step['kind']>> = {
	chart: 'chart',
	image: 'picture',
	smartArt: 'smartArt',
};

/** One kind for a drawing layer that holds only that, or `object`. */
function drawingKind(versions: readonly VersionEntries[], id: string): Step['kind'] {
	const kinds = new Set(
		versions.flatMap(({ sheets }) =>
			(sheets.get(id)?.sheet.drawings ?? []).map(({ kind }) => DRAWING_KIND[kind] ?? 'object'),
		),
	);
	return kinds.size === 1 ? [...kinds][0]! : 'object';
}

export const cellStep = (
	kind: 'cell' | 'cells' | 'note' | 'thread',
	sheet: string,
	address: string,
): Step => ({ kind, name: `${quoteSheetName(sheet)}!${address}` });

/** The place of one entry. */
export function placeOf(
	versions: readonly VersionEntries[],
	entries: ThreeEntries,
	key: string,
): Step[] {
	const { scope, id, kind, name } = parseKey(key);
	const sheet = sheetName(versions, id);
	const inSheet = (step: Step): Step[] => [{ kind: 'sheet', name: sheet }, step];
	const text = PROPERTY_NAME[name];
	if (scope === 'name')
		return id ? inSheet({ kind: 'definedName', name }) : [{ kind: 'definedName', name }];
	if (scope === 'book') {
		if (name.startsWith('style:')) return [{ kind: 'style', name: name.slice('style:'.length) }];
		if (name === 'defaultStyle') return [{ kind: 'style', name: 'Normal' }];
		if (name.startsWith('tableStyle:')) return [{ kind: 'style', name: name.slice(11) }];
		if (name === 'links' || name === 'connections') return [{ kind: 'connection' }];
		if (name === 'slicers') return [{ kind: 'object', name: 'Slicers' }];
		if (name.startsWith('pivotCache:')) return [{ kind: 'object', name: 'PivotTables' }];
		if (name === 'rich' || name.startsWith('part:')) return [{ kind: 'data' }];
		return [
			{
				kind: 'settings',
				...(name.startsWith('properties.')
					? { name: name.slice('properties.'.length) }
					: text && { name: text }),
			},
		];
	}
	switch (kind) {
		case 'cells':
			return [cellStep('cell', sheet, name)];
		case 'merges':
			return [cellStep('cells', sheet, name)];
		case 'notes': {
			const isThread = valuesAt(entries, key).some(
				(note) => isRecord(note) && (note.threadedXml || note.replies || note.threadedPersons),
			);
			return [cellStep(isThread ? 'thread' : 'note', sheet, name)];
		}
		case 'rows':
			return inSheet({ kind: 'row', number: Number(name) });
		case 'cols': {
			const [first, last] = name.split(':');
			return inSheet({ kind: 'column', name: first === last ? first! : name });
		}
		case 'tables': {
			const table = valuesAt(entries, key).find(isRecord);
			return inSheet({ kind: 'table', name: String(table?.displayName ?? name) });
		}
		case 'links':
			return [cellStep('cell', sheet, name.split('#')[0]!), { kind: 'object', name: 'link' }];
		case 'ext': {
			const xml = valuesAt(entries, key).join('');
			if (xml.includes('conditionalFormattings')) return inSheet({ kind: 'conditionalFormatting' });
			if (xml.includes('dataValidations')) return inSheet({ kind: 'validation' });
			if (xml.includes('sparklineGroups')) return inSheet({ kind: 'chart', name: 'Sparklines' });
			return inSheet({ kind: 'settings' });
		}
		case 'role': {
			if (name === 'print') return inSheet({ kind: 'settings', name: 'page setup' });
			if (name === 'drawing') return inSheet({ kind: drawingKind(versions, id) });
			const states = versions.flatMap(({ sheets }) => sheets.get(id) ?? []);
			if (states.some(({ roles }) => roles.hasPivots)) {
				const pivot = states.flatMap((state) => state.sheet.pivotTables ?? [])[0]?.name;
				return inSheet({ kind: 'object', name: pivot ?? 'PivotTables' });
			}
			if (states.some(({ roles }) => roles.hasSlicers))
				return inSheet({ kind: 'object', name: 'Slicers' });
			return inSheet({ kind: 'object' });
		}
	}
	return inSheet({ kind: PROPERTY_KIND[name] ?? 'settings', ...(text ? { name: text } : {}) });
}

const MAX_LINES = 40;

/** What a version has at each entry of an overlap. */
export function showEntries(
	version: VersionEntries,
	keys: readonly string[],
	styles: StyleTable,
): OverlapContent | undefined {
	const present = keys.filter((key) => version.entries.has(key));
	if (!present.length) return undefined;
	const isSingle = keys.length === 1;
	const lines: string[] = [];
	const properties: string[] = [];
	const showStyle = (key: unknown) =>
		jsonEntries(typeof key === 'string' ? styles.get(key) : version.book.styles[0]);
	for (const key of present) {
		if (lines.length >= MAX_LINES && properties.length >= MAX_LINES) break;
		const value = version.entries.get(key);
		const { scope, id, kind, name } = parseKey(key);
		const sheet = version.sheets.get(id)?.sheet;
		const where = isSingle ? '' : `${sheet ? `${quoteSheetName(sheet.name)}!` : ''}${name}`;
		const label = (text: string) => (where ? `${where}: ${text}` : text);
		if (kind === 'cells' && isRecord(value)) {
			const { v, t, f, s, x: _extra, ...rest } = value;
			const text =
				typeof f === 'string' ? `=${f}` : t === 'b' ? String(v).toUpperCase() : String(v ?? '');
			if (text || isSingle) lines.push(label(text));
			if (isSingle) properties.push(...showStyle(s), ...jsonEntries(rest));
		} else if (kind === 'notes' && isRecord(value)) {
			const { text, address: _address, replies, threadedXml: _xml, ...rest } = value;
			lines.push(label(String(text ?? '')));
			for (const reply of Array.isArray(replies) ? replies : [])
				if (isRecord(reply)) lines.push(`${String(reply.author)}: ${String(reply.text)}`);
			if (isSingle) properties.push(...jsonEntries(rest));
		} else if ((kind === 'rows' || kind === 'cols') && isRecord(value)) {
			const { s, ...rest } = value;
			properties.push(...[...(s ? showStyle(s) : []), ...jsonEntries(rest)].map(label));
		} else if (kind === 'role') {
			if (name === 'drawing')
				for (const drawing of sheet?.drawings ?? [])
					lines.push(('name' in drawing && drawing.name) || drawing.kind);
			else if (name === 'other')
				for (const pivot of sheet?.pivotTables ?? []) lines.push(pivot.name);
		} else if (kind === 'tables' && isRecord(value)) {
			const { name: _name, displayName, query: _query, partName: _part, ...rest } = value;
			lines.push(String(displayName));
			properties.push(...jsonEntries(rest).map(label));
		} else if (scope === 'name' && isRecord(value)) lines.push(label(`=${String(value.formula)}`));
		else if (scope === 'book' && typeof value !== 'object' && !isMarkup(value) && !isDigest(name))
			lines.push(label(String(value)));
		else if (typeof value === 'object')
			properties.push(
				...jsonEntries(value)
					.filter((line) => !isMarkup(line))
					.map(label),
			);
	}
	return { text: lines.join('\n'), properties };
}

const isMarkup = (value: unknown) => typeof value === 'string' && value.includes('<');
/** Groups of parts have a digest as their value, which says nothing to a person. */
const isDigest = (name: string) =>
	/^(?:theme|links|connections|macros|ribbon|slicers|rich|pivotCache:|part:|root:)/u.test(name);
