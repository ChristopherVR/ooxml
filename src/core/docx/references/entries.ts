import { mapBlockParagraphs } from '../document-paragraphs';
import { fieldResultSpans } from '../field-result-spans';
import { reviewSourceLength } from '../layout/review-display';
import type { DocumentModel, TextRun } from '../model';
import { referenceInstruction } from './instructions';

export type ReferencePage = (
	paragraphId: string,
	run?: number,
	end?: boolean,
) => string | undefined;

export interface ReferenceEntry {
	paragraphId: string;
	run: number;
	code: NonNullable<ReturnType<typeof referenceInstruction>>;
	format?: Pick<TextRun, 'bold' | 'italic' | 'underline'>;
}

export function referenceEntries(model: DocumentModel) {
	const entries: ReferenceEntry[] = [];
	const bookmarks = new Map<string, { start: string; end: string }>();
	const bookmarkEnds = new Map(model.sourceBookmarkEnds);
	const order = new Map<string, number>();
	mapBlockParagraphs(model.blocks, (paragraph) => {
		order.set(paragraph.id, order.size);
		for (const name of paragraph.bookmarks ?? [])
			if (!bookmarks.has(name))
				bookmarks.set(name, { start: paragraph.id, end: bookmarkEnds.get(name) ?? paragraph.id });
		if (entries.length >= 10_000) return paragraph;
		let offset = 0;
		const offsets = paragraph.runs.map((run) => {
			const start = offset;
			offset += reviewSourceLength(run);
			return start;
		});
		for (const span of fieldResultSpans(paragraph.runs, { resultless: true })) {
			const marker = paragraph.runs[span.from];
			if (marker?.revision?.kind === 'delete' || marker?.revision?.kind === 'moveFrom') continue;
			const code = referenceInstruction(span.instr);
			if (code?.name !== 'XE' && code?.name !== 'TA') continue;
			const run = paragraph.runs[span.code ?? span.from];
			const format: ReferenceEntry['format'] = {};
			if (run?.bold) format.bold = true;
			if (run?.italic) format.italic = true;
			if (run?.underline) format.underline = true;
			entries.push({ paragraphId: paragraph.id, run: offsets[span.from] ?? 0, code, format });
			if (entries.length >= 10_000) break;
		}
		return paragraph;
	});
	for (const [name, id] of model.blockBookmarks ?? [])
		if (!bookmarks.has(name)) bookmarks.set(name, { start: id, end: id });
	return { entries, bookmarks, order };
}

/**
 * The entries an INDEX or TOA field collects: with `\b`, those in the paragraphs of the bookmark
 * it names (ECMA-376 Part 1, 17.16.5), none when there is no such bookmark.
 */
export function collectedEntries(
	{ entries, bookmarks, order }: ReturnType<typeof referenceEntries>,
	code: ReferenceEntry['code'],
): readonly ReferenceEntry[] {
	if (!code.has('b')) return entries;
	const name = code.value('b')?.toLowerCase();
	const range = [...bookmarks].find(([key]) => key.toLowerCase() === name)?.[1];
	const from = range && order.get(range.start);
	if (!range || from === undefined) return [];
	const to = order.get(range.end) ?? from;
	return entries.filter(({ paragraphId }) => {
		const at = order.get(paragraphId);
		return at !== undefined && at >= from && at <= to;
	});
}

/** The id of the document's own style of a built-in name, such as `index 1`. */
export type ReferenceStyle = (name: string) => string | undefined;

export function entryPage(
	entry: ReferenceEntry,
	bookmarks: ReturnType<typeof referenceEntries>['bookmarks'],
	page: ReferencePage,
	separator: string,
): string | undefined {
	const range = entry.code.value('r');
	if (!range) return page(entry.paragraphId, entry.run);
	const target = bookmarks.get(range);
	if (!target) return undefined;
	const from = page(target.start);
	const to = page(target.end, undefined, true);
	return from && to && from !== to ? from + separator + to : from;
}

export function pageReference(format: ReferenceEntry['code'], text: string): TextRun {
	return {
		text,
		...(format.has('b') ? { bold: true } : {}),
		...(format.has('i') ? { italic: true } : {}),
	};
}

export function addPage(
	runs: Map<string, TextRun>,
	code: ReferenceEntry['code'],
	page?: string,
): void {
	if (!page) return;
	const previous = runs.get(page);
	runs.set(page, { ...previous, ...pageReference(code, page) });
}

export function pageRuns(runs: Map<string, TextRun>, separator: string): TextRun[] {
	return [...runs.values()].flatMap((run, index) => (index ? [{ text: separator }, run] : [run]));
}
