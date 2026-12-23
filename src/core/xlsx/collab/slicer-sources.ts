// What the slicers and timelines of a shared workbook filter, and how a frame becomes an entry of
// the room. The workbook is indexed once per read or write, since a room can hold many of them.
import type {
	PivotTable,
	Slicer,
	SlicerBook,
	SlicerCache,
	SlicerFrameObject,
	Table,
	Timeline,
	TimelineCache,
	Workbook,
	Worksheet,
} from '../model';
import { slicerPivotTargets } from '../slicer/targets';
import type { PartIds } from './keyed';
import {
	isSharedFrame,
	settings,
	type SharedCache,
	type SharedFrame,
	SLICER_CACHE,
	viewChecks,
} from './slicer-checks';
import { clone } from './setting-checks';

export type View = Slicer | Timeline;
export type Cache = SlicerCache | TimelineCache;
export type Source =
	| { table: Table; column: number }
	| { targets: { sheet: Worksheet; pivot: PivotTable }[] };

/** The keys the room has for the sheets of the workbook, and for their tables and PivotTables. */
interface SourceKeys {
	sheetKeys: readonly (string | undefined)[];
	ids: (sheetKey: string, part: 'tables' | 'pivots') => PartIds;
}

/** The view and cache each frame draws; none for a placeholder of a file. */
function modelsOf(book: SlicerBook | undefined) {
	const models = new Map<string, { view: View; cache: Cache }>();
	const add = (kind: string, views: readonly View[], caches: readonly Cache[]): void => {
		const byName = new Map([...caches].reverse().map((cache) => [cache.name, cache]));
		for (const view of [...views].reverse()) {
			const cache = byName.get(view.cache);
			if (cache) models.set(`${kind}:${view.name}`, { view, cache });
			else models.delete(`${kind}:${view.name}`);
		}
	};
	if (book) add('slicer', book.slicers, book.caches);
	if (book) add('timeline', book.timelines, book.timelineCaches);
	return models;
}

export class SlicerSources {
	private readonly models;
	private readonly sheets = new Map<string, number>();
	private readonly tables = new Map<number, [Table, number]>();
	/** The sheet of each table and PivotTable there is. */
	private readonly places = new Map<object, Worksheet>();
	private readonly fields = new Map<PivotTable, ReadonlySet<string>>();
	private readonly encoded = new Map<SlicerFrameObject, SharedFrame | undefined>();

	constructor(
		private readonly workbook: Workbook,
		private readonly keys: SourceKeys,
	) {
		this.models = modelsOf(workbook.slicers);
		workbook.sheets.forEach((sheet, index) => {
			const key = keys.sheetKeys[index];
			if (key !== undefined) this.sheets.set(key, index);
			for (const table of sheet.tables) {
				this.places.set(table, sheet);
				if (!this.tables.has(table.id)) this.tables.set(table.id, [table, index]);
			}
			for (const pivot of sheet.pivotTables ?? []) this.places.set(pivot, sheet);
		});
	}

	modelOf(frame: SlicerFrameObject): { view: View; cache: Cache } | undefined {
		return this.models.get(`${frame.kind}:${frame.name}`);
	}

	/** Whether the table, or one of the PivotTables, that a frame filters is still there. */
	isAlive(frame: SlicerFrameObject): boolean {
		const cache = this.modelOf(frame)?.cache;
		if (!cache) return false;
		return 'source' in cache && cache.source.kind === 'table'
			? this.tables.has(cache.source.tableId)
			: slicerPivotTargets(this.workbook, cache).length > 0;
	}

	/** The entry of a frame; undefined when the room cannot carry it. */
	encode(frame: SlicerFrameObject): SharedFrame | undefined {
		if (!this.encoded.has(frame)) this.encoded.set(frame, this.encodeFrame(frame));
		return this.encoded.get(frame);
	}

	private encodeFrame(frame: SlicerFrameObject): SharedFrame | undefined {
		const model = this.modelOf(frame);
		const cache = model && this.encodeCache(model.cache);
		if (!cache) return undefined;
		const { kind, name, anchor } = frame;
		const out = clone({ kind, name, anchor, view: settings(model.view, viewChecks(kind)), cache });
		return isSharedFrame(out) ? out : undefined;
	}

	private encodeCache(cache: Cache): SharedCache | undefined {
		const refOf = (index: number, part: 'tables' | 'pivots', item: object) => {
			const sheet = this.keys.sheetKeys[index];
			const key = sheet === undefined ? undefined : this.keys.ids(sheet, part).byItem.get(item);
			return key === undefined ? undefined : `${sheet}/${key}`;
		};
		const base = { name: cache.name, field: cache.sourceName };
		if ('source' in cache && cache.source.kind === 'table') {
			const found = this.tables.get(cache.source.tableId);
			const table = found && refOf(found[1], 'tables', found[0]);
			if (table === undefined) return undefined;
			return { ...base, table, column: cache.source.column, ...settings(cache, SLICER_CACHE) };
		}
		// A report the room does not carry keeps its slicers and timelines on this peer too.
		const pivots = slicerPivotTargets(this.workbook, cache).map(({ sheetIndex, pivot }) =>
			refOf(sheetIndex, 'pivots', pivot),
		);
		if (!pivots.length || pivots.includes(undefined)) return undefined;
		const id =
			'source' in cache
				? cache.source.kind === 'pivot' && cache.source.pivotCacheId
				: cache.pivotCacheId;
		return {
			...base,
			pivots: pivots as string[],
			id: id as number,
			...('source' in cache && settings(cache, SLICER_CACHE)),
		};
	}

	/** What an entry's cache filters here, or undefined when none of it is in the workbook. */
	of({ kind, cache }: SharedFrame): Source | undefined {
		if (cache.table !== undefined) {
			const table = this.at(cache.table, 'tables') as Table | undefined;
			if (!table?.headerRow || table.filterNotModeled) return undefined;
			if (!table.columns.some((entry) => entry.sourceId === cache.column)) {
				// Another edit of the table won over the one that numbered its columns for this slicer.
				const column = table.columns.find((entry) => entry.name === cache.field);
				if (!column || column.sourceId !== undefined) return undefined;
				let next = Math.max(0, ...table.columns.map((entry) => entry.sourceId ?? 0)) + 1;
				for (const entry of table.columns) entry.sourceId ??= next++;
				return { table, column: column.sourceId! };
			}
			return { table, column: cache.column! };
		}
		const targets = new Map<PivotTable, { sheet: Worksheet; pivot: PivotTable }>();
		for (const ref of cache.pivots ?? []) {
			const pivot = this.at(ref, 'pivots') as PivotTable | undefined;
			if (
				pivot &&
				this.fieldsOf(pivot).has(cache.field) &&
				pivot.pageFilter?.field !== cache.field &&
				(kind === 'slicer' || pivot.dateFields?.includes(cache.field))
			)
				targets.set(pivot, { sheet: this.places.get(pivot)!, pivot });
		}
		return targets.size ? { targets: [...targets.values()] } : undefined;
	}

	/** The table or PivotTable an entry names, while it is on the sheet the entry says. */
	private at(ref: string, part: 'tables' | 'pivots'): object | undefined {
		const cut = ref.indexOf('/');
		const key = ref.slice(0, cut);
		const sheet = this.workbook.sheets[this.sheets.get(key) ?? -1];
		const item = sheet && this.keys.ids(key, part).byKey.get(ref.slice(cut + 1));
		return item && this.places.get(item) === sheet ? item : undefined;
	}

	private fieldsOf(pivot: PivotTable): ReadonlySet<string> {
		const known = this.fields.get(pivot) ?? new Set(pivot.fields);
		this.fields.set(pivot, known);
		return known;
	}
}
