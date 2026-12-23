import { loadDocument } from '../../../docx/load';
import { MAX_FORMAT_CHANGES } from '../../../docx/load/rtf-format-changes';
import { readRtf } from '../../../docx/load/rtf';
import type { SecurityCase } from '../case';

export const cases: readonly SecurityCase[] = [
	{
		// Names that are never ended, ends without a start and authors that do not exist.
		name: 'RTF bookmarks and tracked changes without partners cost time in proportion',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const marks = Array.from(
				{ length: 10_000 },
				(_, i) => `{\\*\\bkmkstart s${i}}{\\*\\bkmkend e${i}}{\\revised\\revauth999999 x}`,
			).join('');
			const bytes = new TextEncoder().encode(`{\\rtf1\\ansi ${marks}\\par}`);
			const { model } = await loadDocument(bytes);
			const paragraph = model.blocks[0];
			if (paragraph?.type !== 'paragraph') return undefined;
			const authors = new Set(paragraph.runs.flatMap((run) => run.revision?.author ?? []));
			return { bookmarks: paragraph.bookmarks ?? [], authors: [...authors] };
		},
		expected: { bookmarks: [], authors: ['Unknown'] },
	},
	{
		// One old-properties group is written again with every run it covers.
		name: 'RTF tracked formatting stops at a fixed number of changes',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const runs = '{x}'.repeat(MAX_FORMAT_CHANGES + 5_000);
			const bytes = new TextEncoder().encode(
				`{\\rtf1\\ansi\\b\\crauth1{\\*\\oldcprops \\b0 }${runs}\\par}`,
			);
			const { model } = await readRtf(bytes, undefined, false);
			const paragraph = model.blocks[0];
			if (paragraph?.type !== 'paragraph') return undefined;
			return {
				text: paragraph.runs.reduce((total, run) => total + run.text.length, 0),
				changes: paragraph.runs.filter((run) => run.formatRevision).length,
				told: model.warnings.some((warning) => warning.includes('tracked formatting')),
			};
		},
		expected: { text: 25_000, changes: 20_000, told: true },
	},
	{
		// Rows whose cells never line up would make a grid column of every edge.
		name: 'RTF rows of many different edges do not make a grid of them all',
		limits: { ms: 10_000, heapMb: 512 },
		async run() {
			const rows = Array.from(
				{ length: 5_000 },
				(_, i) => `\\trowd\\trleft${i}\\cellx${10_000 + i}\\intbl x\\cell\\row`,
			).join('');
			const bytes = new TextEncoder().encode(`{\\rtf1\\ansi${rows}\\pard end\\par}`);
			const { model } = await readRtf(bytes, undefined, false);
			const table = model.blocks[0];
			if (table?.type !== 'table') return undefined;
			return { rows: table.rows.length, grid: table.grid?.length ?? 0 };
		},
		expected: { rows: 5_000, grid: 0 },
	},
];
