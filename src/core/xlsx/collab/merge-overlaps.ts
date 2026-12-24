// Which overlaps of two saved workbooks can be settled by a choice: a cell, a note, and the size and
// format of a row or column, each taken whole from one version. Anything that other parts of the
// workbook describe too (table headers, array formulas, renamed sheets) is not one of them.
import type * as Y from 'yjs';
import { jsonEntries, SnapshotOverlaps } from '../../collab/merge-overlaps';
import {
	mergeSnapshotValue,
	snapshotEqual,
	type SnapshotResolver,
} from '../../collab/merge-values';
import type { MergeChoices, MergeOverlapStep, OverlapContent } from '../../text/merge-overlap';
import { type CellRange, parseAddress, quoteSheetName } from '../address';
import type { Workbook, Worksheet } from '../model';
import { mergeCell } from './merge-cell';
import { isPlainNote, mergeNote, notesResolver } from './merge-notes';
import type { workbookResidual } from './merge-residual';
import { childMap, isRecord, sharedWorkbook } from './schema';
import { sheetEntries } from './sheets';

type Residual = ReturnType<typeof workbookResidual>;
/** One version of the workbook, as a model and as the shared maps. */
export interface WorkbookVersion {
	book: Workbook;
	doc: Y.Doc;
	residual: Residual;
}

const CELL = /^xlsx:sheets\/(.+)\/cells\/([A-Z]+\d+)$/u;
const LINE = /^xlsx:sheets\/(.+)\/(rows|cols)\/(\d+|[A-Z]+:[A-Z]+)$/u;
const NOTE = /^xlsx:comments\/(.+)\/([A-Z]+\d+)$/u;
const MODEL_NOTE = /^workbook\/sheets\/(.+)\/properties\/comments\/([A-Z]+\d+)$/u;

const contains = ({ start, end }: CellRange, row: number, col: number) =>
	row >= start.row && row <= end.row && col >= start.col && col <= end.col;

/** Whether what a cell holds is also written elsewhere in its sheet. */
function isBound(sheet: Worksheet | undefined, row: number, col: number): boolean {
	if (!sheet) return false;
	return (
		sheet.tables.some(
			({ range }) =>
				contains(range, row, col) && (row === range.start.row || row === range.end.row),
		) ||
		sheet.merges.some(
			(range) => contains(range, row, col) && !(row === range.start.row && col === range.start.col),
		)
	);
}

/** What a cell holds without its format, or the text of a note, to look for it elsewhere. */
export function contentOf(entry: unknown): string | undefined {
	if (!isRecord(entry)) return undefined;
	if (typeof entry.f === 'string') return `=${entry.f}`;
	const value = entry.v ?? entry.text;
	return value === undefined || value === null || value === ''
		? undefined
		: `${typeof value} ${String(value)}`;
}

/** How often a version has each content, in cells and in notes. */
function contentCounts({ book, doc }: WorkbookVersion) {
	const count = (entries: Iterable<unknown>) => {
		const counts = new Map<string, number>();
		for (const entry of entries) {
			const content = contentOf(entry);
			if (content) counts.set(content, (counts.get(content) ?? 0) + 1);
		}
		return counts;
	};
	return {
		cell: count(
			sheetEntries(sharedWorkbook(doc).sheets).flatMap(({ map }) => [
				...(childMap(map, 'cells')?.values() ?? []),
			]),
		),
		note: count(book.sheets.flatMap(({ comments }) => comments)),
	};
}

export function workbookOverlaps(
	versions: readonly WorkbookVersion[],
	choices: MergeChoices | undefined,
) {
	const overlaps = new SnapshotOverlaps(choices);
	const sheets = versions.map(({ book, doc }) => {
		const byId = new Map(book.sheets.map((sheet) => [sheet.sheetId, sheet]));
		return new Map(
			sheetEntries(sharedWorkbook(doc).sheets).map((entry) => [
				entry.key,
				{ name: entry.name, sheet: byId.get(entry.sheetId) },
			]),
		);
	});
	const nameOf = (key: string) =>
		(sheets[1]!.get(key) ?? sheets[2]!.get(key) ?? sheets[0]!.get(key))?.name ?? '';
	/** A sheet's key is new in each merge; its id in the files is not. */
	const sheetPart = (key: string) => {
		const own = sheets.find((version) => version.get(key))?.get(key);
		return `sheet ${own?.sheet?.sheetId ?? key}`;
	};
	const addressStep = (kind: 'cell' | 'note', key: string, address: string): MergeOverlapStep => ({
		kind,
		name: `${quoteSheetName(nameOf(key))}!${address}`,
	});
	const styleOf = (key: unknown): unknown => {
		if (typeof key !== 'string') return versions[0]!.book.styles[0];
		for (const { doc } of versions) {
			const style = sharedWorkbook(doc).styles.get(key);
			if (style) return style;
		}
		return undefined;
	};
	const showEntry = (version: unknown): OverlapContent => {
		const { v, t, f, s, ...rest } = isRecord(version) ? version : {};
		const text =
			typeof f === 'string' ? `=${f}` : t === 'b' ? String(v).toUpperCase() : String(v ?? '');
		return { text, properties: [...jsonEntries(styleOf(s)), ...jsonEntries(rest)] };
	};
	let counts: ReturnType<typeof contentCounts>[] | undefined;
	/**
	 * Whether a version moved content to or from here, as an inserted or deleted row does to all
	 * below it: the other version's change is to another item then, and taking it would lose or
	 * double one.
	 */
	const hasMoved = (kind: 'cell' | 'note', entries: readonly unknown[]): boolean => {
		const [before, ...own] = entries.map(contentOf);
		counts ??= versions.map(contentCounts);
		return own.some((content, branch) => {
			if (content === before) return false;
			const [old, now] = [counts![0]![kind], counts![branch + 1]![kind]];
			const used = (content && old.get(content)) || 0;
			return (
				(before !== undefined && (now.get(before) ?? 0) >= (old.get(before) ?? 0)) ||
				(used > 0 && now.get(content!)! <= used)
			);
		});
	};
	const isCellFree = (key: string, address: string, entries: readonly unknown[]): boolean => {
		const at = parseAddress(address);
		if (!at) return false;
		// An array formula is more than its cell.
		if (entries.some((entry) => isRecord(entry) && (entry.a || entry.d))) return false;
		if (sheets.some((own) => isBound(own.get(key)?.sheet, at.row, at.col))) return false;
		const extras = versions.map(
			({ residual }) => residual.sheets[key]?.cells[`${at.row},${at.col}`],
		);
		return extras.every((extra) => snapshotEqual(extra, extras[0]));
	};
	const showNote = (version: unknown): OverlapContent => {
		const data = isRecord(version) && isRecord(version.d) ? version.d : version;
		const { text, address: _address, ...rest } = isRecord(data) ? data : {};
		return { text: typeof text === 'string' ? text : '', properties: jsonEntries(rest) };
	};
	const noteData = (version: unknown) =>
		isRecord(version) && 'd' in version ? version.d : version;

	/** Tries `merge`; where the versions overlap in something that can be chosen, asks for a choice. */
	const orChoose =
		(merge: SnapshotResolver): SnapshotResolver =>
		(base, local, remote, path, issues) => {
			const cell = CELL.exec(path);
			const line = LINE.exec(path);
			const note = NOTE.exec(path) ?? MODEL_NOTE.exec(path);
			const found = cell ?? line ?? note;
			if (!found) return merge(base, local, remote, path, issues);
			const own: string[] = [];
			const value = mergeSnapshotValue(base, local, remote, path, own, merge);
			if (!own.length) return { value };
			const [, key = '', item = ''] = found;
			const entries = [base, local, remote] as const;
			const settle = (
				part: string,
				place: MergeOverlapStep[],
				show: (version: unknown) => OverlapContent,
			) => overlaps.settle({ part, place, versions: entries, show }, own[0]!, issues);
			if (cell && isCellFree(key, item, entries) && !hasMoved('cell', entries))
				return settle(
					`${sheetPart(key)} cell ${item}`,
					[addressStep('cell', key, item)],
					showEntry,
				);
			if (
				note &&
				entries.every((entry) => entry === undefined || isPlainNote(noteData(entry))) &&
				!hasMoved('note', entries.map(noteData))
			)
				return settle(`${sheetPart(key)} note ${item}`, [addressStep('note', key, item)], showNote);
			if (line && entries.every(isRecord)) {
				const [, , list, span = ''] = line;
				const filtered = entries.map((entry) => isRecord(entry) && entry.filtered);
				if (filtered.every((flag) => flag === filtered[0]))
					return settle(
						`${sheetPart(key)} ${list} ${span}`,
						[
							{ kind: 'sheet', name: nameOf(key) },
							list === 'rows'
								? { kind: 'row', number: Number(span) }
								: {
										kind: 'column',
										name: span
											.split(':')
											.filter((c, i, a) => c !== a[i - 1])
											.join(':'),
									},
						],
						showEntry,
					);
			}
			issues.push(...own);
			return { value: undefined };
		};
	return { overlaps, cells: orChoose(mergeCell), notes: notesResolver(orChoose(mergeNote)) };
}
