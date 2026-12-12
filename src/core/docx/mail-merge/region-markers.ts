import { fieldResultSpans } from '../field-result-spans';
import type { Block, Paragraph, Table } from '../model';
import { mergeFieldColumn } from './field-values';
import type { Region } from './paragraph-regions';

/** A region marker field: `TableStart:<name>` or `TableEnd:<name>`. */
export function regionMarker(instruction: string): { start: boolean; name: string } | undefined {
	const column = mergeFieldColumn(instruction);
	const match = column && /^Table(Start|End):(.+)$/i.exec(column);
	return match ? { start: match[1]!.toLowerCase() === 'start', name: match[2]! } : undefined;
}

interface Marker {
	start: boolean;
	name: string;
	from: number;
	to: number;
}

const markersOf = (paragraph: Paragraph): Marker[] =>
	fieldResultSpans(paragraph.runs, { resultless: true })
		.sort((a, b) => a.from - b.from)
		.flatMap(({ instr, from, to }) => {
			const marker = regionMarker(instr);
			return marker ? [{ ...marker, from, to }] : [];
		});

/** Pairs markers in order; `at` is the position (row or block index) of each marker. */
export function pairMarkers(markers: { marker: Marker; at: number }[], rows = false): Region[] {
	const pairs: Region[] = [];
	const stack: Region[] = [];
	for (const { marker, at } of markers) {
		if (marker.start) {
			if (stack.length >= 32) throw new RangeError('Too many nested merge regions.');
			stack.push({
				name: marker.name,
				from: at,
				to: at,
				firstRun: marker.from,
				lastRun: marker.to,
				children: [],
			});
			continue;
		}
		const open = stack.pop();
		if (!open || marker.name !== open.name)
			throw new Error(`Unmatched TableEnd:${marker.name} in merge template.`);
		open.to = at;
		open.lastRun = marker.to;
		const siblings = stack.at(-1)?.children ?? pairs;
		if (
			rows &&
			(siblings.at(-1)?.to === open.from ||
				open.children[0]?.from === open.from ||
				open.children.at(-1)?.to === at)
		)
			throw new Error('Nested and adjacent table regions need distinct boundary rows.');
		siblings.push(open);
	}
	if (stack.length)
		throw new Error(`Unmatched TableStart:${stack.at(-1)!.name} in merge template.`);
	return pairs;
}

export function* allRegions(pairs: Region[]): Generator<Region> {
	for (const pair of pairs) {
		yield pair;
		yield* allRegions(pair.children);
	}
}

export const rowMarkers = (table: Table) =>
	table.rows.flatMap((row, at) =>
		row.flatMap((cell) => cell.paragraphs.flatMap(markersOf).map((marker) => ({ marker, at }))),
	);

export const blockMarkers = (blocks: readonly Block[]) =>
	blocks.flatMap((block, at) =>
		block.type === 'paragraph' ? markersOf(block).map((marker) => ({ marker, at })) : [],
	);
