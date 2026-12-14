import { VbaHostError } from './host-objects';
import { checkRange, type Span, type WordStory, type WordStoryPort } from './word-story';

/** Absolute main-story offsets. Each cell includes its trailing CR + BEL.
 * Each row has another CR + BEL after its last cell.
 * Omit rows for a complex table so later tables keep their original indexes. */
export interface WordTable extends Span {
	readonly name?: string;
	readonly rows?: readonly (readonly Span[])[];
}

export function intersects(a: Span, b: Span) {
	return a.start < b.end && (a.end > b.start || a.start === b.start);
}

function validate(table: WordTable, text: string) {
	const rows = table.rows;
	if (!rows) throw new VbaHostError(4605, 'This table does not have a simple rectangular grid.');
	const width = rows[0]?.length;
	if (!width) throw new VbaHostError(4605);
	if (rows.length * width > 65_536) throw new VbaHostError(7);
	let offset = table.start;
	for (const row of rows) {
		if (row.length !== width) throw new VbaHostError(4605);
		for (const span of row) {
			checkRange(span, table.end);
			if (
				span.start !== offset ||
				span.end - offset < 2 ||
				!text.endsWith('\r\u0007', span.end) ||
				text.indexOf('\u0007', offset) !== span.end - 1
			)
				throw new VbaHostError(4605);
			offset = span.end;
		}
		if (!text.startsWith('\r\u0007', offset)) throw new VbaHostError(4605);
		offset += 2;
	}
	if (offset !== table.end) throw new VbaHostError(4605);
	return { rows, width };
}

/** Both APIs resolve cell coordinates again after a macro edit. Revision
 * checks prevent an old handle from addressing a different editor document. */
export function storyTables(input: WordStoryPort, story: WordStory) {
	let version: object | string | undefined;
	let entries: {
		index: number;
		name: string;
		table: WordTable;
		grid?: ReturnType<typeof validate>;
	}[] = [];
	const list = () => {
		const text = input.text();
		const current = input.revision?.() ?? text;
		if (version !== current) {
			const tables = input.tables?.() ?? [];
			if (tables.length > 4096) throw new VbaHostError(7);
			let offset = 0;
			entries = tables.map((table, index) => {
				checkRange(table, text.length);
				if (table.start < offset) throw new VbaHostError(4605);
				offset = table.end;
				return { index, name: table.name ?? 'Table' + (index + 1), table };
			});
			version = current;
		}
		return entries;
	};
	const open = ({ index, name }: { index: number; name: string }) => {
		const guard = story.track(0, 0);
		const get = () => {
			guard.read();
			const entry = list()[index];
			if (!entry || entry.name !== name) throw new VbaHostError(5825);
			return entry;
		};
		const grid = () => {
			const entry = get();
			return (entry.grid ??= validate(entry.table, input.text()));
		};
		const cell = (row: number, column: number, error = 5941) => {
			const span = grid().rows[row]?.[column];
			if (!span) throw new VbaHostError(error);
			return span;
		};
		return {
			name,
			grid,
			cell,
			read: () => {
				grid();
				return get().table;
			},
		};
	};
	return { list, open };
}

export type StoryTable = ReturnType<ReturnType<typeof storyTables>['open']>;
