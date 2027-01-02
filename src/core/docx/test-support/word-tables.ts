// The case files of `scripts/docx-word-table-cases.py`: hand-written tables with the grid Word 16
// saved for each and, for some, the lines, fills and texts of its PDF export.
import { readFileSync } from 'node:fs';
import { loadDocx, type DocumentModel, type Table } from '../index';
import { layoutDocumentModel } from '../layout/layout';
import type { TextMeasurer } from '../layout/measure';
import type { LayoutCellGeometry, LayoutResult, LayoutTableBox } from '../layout/result';
import {
	spacedCellFill,
	spacedFrameFill,
	spacedRowRules,
	type SpacedRowFill,
} from '../layout/spaced-row-paint';
import { packProbe } from '../word-spacing-docs';

export interface WordPage {
	/** Colour, upright or level, position, start and end, in points. */
	lines: [string, 'V' | 'H', number, number, number][];
	/** Colour and box, in points. */
	fills: [string, number, number, number, number][];
	/** Text and the origin of its baseline, in points. */
	texts: [string, number, number][];
}

export interface WordTableCase {
	mode?: number;
	styles?: string;
	body: string;
	grid: number[];
	/** The grid of a table in the first cell. */
	nestedGrid?: number[];
	pages?: WordPage[];
}

/** Courier New, the only font of the cases: every character advances 1229/2048 em. */
export const courier: TextMeasurer = {
	widthOf: (text, font) =>
		[...text].filter((ch) => ch !== '\t' && ch !== '\n').length * font.sizePx * (1229 / 2048),
	lineHeightOf: (font) => font.sizePx * 1.1328,
};
/** From the top of a line of 11 pt Courier New to its baseline, in points. */
const ASCENT = 9.16;

/** A case file with its shared parts filled in. */
export function wordTableCases(file: URL): Record<string, WordTableCase> {
	const { parts, cases } = JSON.parse(readFileSync(file, 'utf8')) as {
		parts: Record<string, string>;
		cases: Record<string, WordTableCase>;
	};
	const fillIn = (text: string) => text.replace(/\{(\w+)\}/g, (_, name: string) => parts[name]!);
	return Object.fromEntries(
		Object.entries(cases).map(([name, entry]) => [
			name,
			{ ...entry, body: fillIn(entry.body), styles: fillIn(entry.styles ?? '') },
		]),
	);
}

/** The widest border a case asks for, in points. */
export const widestBorder = ({ body }: WordTableCase): number =>
	Math.max(0.5, ...[...body.matchAll(/w:sz="(\d+)"/g)].map(([, size]) => Number(size) / 8));

export const wordTableBytes = ({ body, mode, styles }: WordTableCase): Promise<Uint8Array> =>
	packProbe(body, undefined, mode ?? 15, false, styles);

export async function layOutCase(
	entry: WordTableCase,
): Promise<{ model: DocumentModel; table: Table; layout: LayoutResult }> {
	const { model } = await loadDocx(await wordTableBytes(entry));
	const table = model.blocks.find((block): block is Table => block.type === 'table')!;
	return { model, table, layout: layoutDocumentModel(model, courier) };
}

export const firstTableBox = (layout: LayoutResult): LayoutTableBox =>
	layout.pages[0]!.columns[0]!.blocks.find(
		(block): block is LayoutTableBox => block.kind === 'table',
	)!;

const PT = 0.75;

/** The fill of a cell in a row without cell spacing, inside its borders. */
function plainCellFill(
	{ xPx, widthPx, shading, borders }: LayoutCellGeometry,
	heightPx: number,
): SpacedRowFill[] {
	if (!shading) return [];
	const top = borders?.top?.widthPx ?? 0;
	return [{ xPx, yPx: top, widthPx, heightPx: heightPx - top, color: shading }];
}

/** The lines, fills and texts of a layout whose tables have cell spacing, as `WordPage`s. */
export function drawnPages(layout: LayoutResult): WordPage[] {
	return layout.pages.map((page) => {
		const drawn: WordPage = { lines: [], fills: [], texts: [] };
		const hex = (color: string | undefined) => (color ?? '').replace('#', '').toUpperCase();
		const drawTable = (table: LayoutTableBox, x: number, y: number, nested = false) => {
			for (const row of table.rows) {
				const top = y + row.yPx;
				for (const fill of [
					...spacedFrameFill(row),
					...(row.geometry ?? []).flatMap((cell) =>
						cell.box ? spacedCellFill(cell) : plainCellFill(cell, row.heightPx),
					),
				])
					drawn.fills.push([
						hex(fill.color),
						(x + fill.xPx) * PT,
						(top + fill.yPx) * PT,
						(x + fill.xPx + fill.widthPx) * PT,
						(top + fill.yPx + fill.heightPx) * PT,
					]);
				for (const { border, xPx, yPx, lengthPx, horizontal } of spacedRowRules(row)) {
					const [at, start] = horizontal ? [top + yPx, x + xPx] : [x + xPx, top + yPx];
					drawn.lines.push([
						hex(border.color),
						horizontal ? 'H' : 'V',
						at * PT,
						start * PT,
						(start + lengthPx) * PT,
					]);
				}
				for (const [index, cell] of (row.geometry ?? []).entries()) {
					const free = Math.max(0, (cell.alignmentHeightPx ?? row.heightPx) - cell.contentHeightPx);
					const shift =
						cell.verticalAlign === 'center' ? free / 2 : cell.verticalAlign === 'bottom' ? free : 0;
					const left = x + cell.xPx + cell.paddingLeftPx;
					// The outermost cell lists the paragraphs of the tables in it too.
					for (const block of nested ? [] : (row.cells[index] ?? []))
						for (const line of block.lines) {
							const text = line.fragments.map((fragment) => fragment.text).join('');
							if (text.trim())
								drawn.texts.push([
									text.trim(),
									(left + (block.xPx ?? 0) + (line.fragments[0]?.xPx ?? 0)) * PT,
									(top + shift + block.yPx + line.yPx) * PT + ASCENT,
								]);
						}
					for (const inner of row.cellTables?.[index] ?? [])
						drawTable(inner, left + (inner.xPx ?? 0), top + shift + inner.yPx, true);
				}
			}
		};
		for (const column of page.columns)
			for (const block of column.blocks)
				if (block.kind === 'table')
					drawTable(
						block,
						page.marginLeftPx + column.xPx + (block.xPx ?? 0),
						page.marginTopPx + block.yPx,
					);
		return drawn;
	});
}

/** The parts of a line at most `gap` apart as one line, and the parts of a fill as one box. */
function joined({ lines, fills, texts }: WordPage, gap: number): WordPage {
	const runs: WordPage['lines'] = [];
	const inOrder = [...lines].sort(
		(a, b) => a[0].localeCompare(b[0]) || a[1].localeCompare(b[1]) || a[2] - b[2] || a[3] - b[3],
	);
	for (const line of inOrder) {
		const last = runs.at(-1);
		const continues =
			last?.[0] === line[0] &&
			last[1] === line[1] &&
			Math.abs(last[2] - line[2]) < 0.15 &&
			line[3] >= last[3] - gap &&
			line[3] <= last[4] + gap;
		if (continues) last[4] = Math.max(last[4], line[4]);
		else runs.push([...line]);
	}
	const boxes = new Map<string, WordPage['fills'][number]>();
	for (const fill of fills) {
		const box = boxes.get(fill[0]);
		if (!box) boxes.set(fill[0], [...fill]);
		else {
			box[1] = Math.min(box[1], fill[1]);
			box[2] = Math.min(box[2], fill[2]);
			box[3] = Math.max(box[3], fill[3]);
			box[4] = Math.max(box[4], fill[4]);
		}
	}
	return { lines: runs, fills: [...boxes.values()], texts };
}

/**
 * What a page misses of what Word drew, or has beyond it; positions may differ by `tolerance`. Word
 * ends a line where another of `lineWidth` crosses it, and draws the corner on its own.
 */
export function pageDifferences(
	wordPage: WordPage,
	drawnPage: WordPage,
	lineWidth = 0.5,
	tolerance = 0.6,
): string[] {
	const word = joined(wordPage, 3 * lineWidth + 0.1);
	const drawn = joined(drawnPage, 3 * lineWidth + 0.1);
	const compare = <T extends (string | number)[]>(
		kind: string,
		wanted: readonly T[],
		found: readonly T[],
		slack: (index: number) => number,
	): string[] => {
		const left = [...found];
		const missing = wanted.filter((item) => {
			const at = left.findIndex((other) =>
				item.every((value, index) =>
					typeof value === 'number'
						? Math.abs(value - Number(other[index])) <= slack(index)
						: value === other[index],
				),
			);
			if (at >= 0) left.splice(at, 1);
			return at < 0;
		});
		return [
			...missing.map((item) => `${kind} of Word not drawn: ${item.join(' ')}`),
			...left.map((item) => `${kind} drawn beyond Word: ${item.join(' ')}`),
		];
	};
	return [
		...compare('line', word.lines, drawn.lines, (index) => tolerance + (index > 2 ? lineWidth : 0)),
		// Word leaves white out, and fills some cells up to the middle of their lines.
		...compare(
			'fill',
			word.fills,
			drawn.fills.filter(([color]) => color !== 'FFFFFF'),
			() => tolerance + 0.1,
		),
		...compare('text', word.texts, drawn.texts, () => tolerance),
	];
}

/** The lines of text of a layout's body and tables in points: a part at each side of an object. */
export function drawnLines(layout: LayoutResult): WordPage['texts'][] {
	const inTables = drawnPages(layout);
	return layout.pages.map((page, index) => {
		const drawn: WordPage['texts'] = [];
		for (const column of page.columns)
			for (const block of column.blocks) {
				if (block.kind !== 'paragraph') continue;
				const left = page.marginLeftPx + column.xPx + (block.xPx ?? 0);
				for (const line of block.lines) {
					let endPx = Number.NEGATIVE_INFINITY;
					for (const { text, xPx, widthPx } of line.fragments) {
						if (xPx - endPx < 0.5) drawn.at(-1)![0] += text;
						else if (text.trim())
							drawn.push([
								text,
								(left + xPx) * PT,
								(page.marginTopPx + block.yPx + line.yPx) * PT + ASCENT,
							]);
						else continue;
						endPx = xPx + widthPx;
					}
				}
			}
		return [...drawn, ...inTables[index]!.texts].map(([text, x, y]) => [text.trim(), x, y]);
	});
}
