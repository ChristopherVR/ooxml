// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The calculated fields of a form filled without the editor, brought up to date after the values
// are in: what they read (other fields, bookmarks) and which of them can be written.
import { documentParagraphs } from './cell-blocks';
import { isContentControlLocked } from './content-control-model';
import { bookmarkNumbers, calculateFormText, type BookmarkedText } from './form-calculation';
import {
	formFieldSites,
	formStories,
	legacyResult,
	RUN_STRUCTURE,
	siteCell,
} from './form-fill-sites';
import { moveMarkers, runPositions } from './inline-marker-positions';
import type { DocumentModel, Paragraph, TextRun } from './model';
import { anchorsCurrent, type ParagraphAnchors, type TextAnchor } from './text-anchors';

/** Whether `run` is text alone. A field or a control around it does not matter. */
const isPlain = (run: TextRun): boolean =>
	!RUN_STRUCTURE.some(
		(key) => key !== 'contentControl' && key !== 'fieldInstanceId' && run[key] !== undefined,
	);

const formParagraphs = (model: DocumentModel): Paragraph[] =>
	[...formStories(model).keys()].flatMap((blocks) => documentParagraphs(blocks));

/** The runs of each paragraph with bookmarks as its anchors were placed among them. */
export type BookmarkedRuns = ReadonlyMap<ParagraphAnchors, readonly TextRun[]>;

/** Read before a form is filled: a paragraph keeps its anchors while its runs change. */
export function bookmarkedRuns(model: DocumentModel): BookmarkedRuns {
	const found = new Map<ParagraphAnchors, readonly TextRun[]>();
	for (const { runs, bookmarkAnchors } of formParagraphs(model))
		if (bookmarkAnchors?.anchors.length && anchorsCurrent(runs, bookmarkAnchors))
			found.set(bookmarkAnchors, [...runs]);
	return found;
}

/** The text of `runs` from one character position to another, when it is text alone. */
function plainText(runs: readonly TextRun[], from: number, to: number): string | undefined {
	const positions = runPositions(runs);
	let text = '';
	for (const [index, run] of runs.entries()) {
		const [start, end] = [positions[index]!, positions[index + 1]!];
		if (start >= to) break;
		if (end <= from || end === start) continue;
		if (!isPlain(run)) return undefined;
		text += run.text.slice(Math.max(0, from - start), to - start);
	}
	return text;
}

/** The paragraphs with bookmarks, their anchors moved with the text that was filled in. */
function bookmarkedText(model: DocumentModel, before: BookmarkedRuns): BookmarkedText[] {
	return formParagraphs(model).flatMap(({ runs, bookmarkAnchors }) => {
		const placed = bookmarkAnchors && before.get(bookmarkAnchors);
		if (!placed) return [];
		const same = placed.length === runs.length && placed.every((run, at) => run === runs[at]);
		const anchors: readonly TextAnchor[] = same
			? bookmarkAnchors.anchors
			: moveMarkers(
					placed,
					runs,
					bookmarkAnchors.anchors.map((anchor) => ({
						anchor,
						position: anchor.offset,
						opening: anchor.edge === 'start',
					})),
				).map(({ anchor, position }) => ({ ...anchor, offset: position }));
		return [{ anchors, text: (from: number, to: number) => plainText(runs, from, to) }];
	});
}

/** Re-read the sites after filling. Earlier edits may have moved a marker. */
export function refreshFormCalculations(model: DocumentModel, bookmarked: BookmarkedRuns): void {
	const fields = formFieldSites(model).flatMap((site) => {
		const field = site.formField;
		if (!field) return [];
		const runs = site.paragraph.runs;
		const begin = runs[site.from]!;
		const range = legacyResult(site);
		const result = range ? runs.slice(range.from, range.to + 1) : [];
		const locked =
			begin.fieldFlags?.locked ||
			result.some((run) => run.fieldFlags?.locked) ||
			isContentControlLocked(site.paragraph.contentControl, 'content') ||
			(site.place && isContentControlLocked(siteCell(site)?.contentControl, 'content')) ||
			isContentControlLocked(begin.contentControl, 'content') ||
			result.some((run) => isContentControlLocked(run.contentControl, 'content'));
		// A result in several formats is one value: it is read, as a locked one is, but not rewritten.
		const usable = field.textInput?.type !== 'calculated' || (result.length === 1 && !locked);
		return [
			{
				site,
				field,
				range,
				locale: result[0]?.language ?? begin.language,
				text:
					result.length && usable && result.every(isPlain)
						? result.map((run) => run.text).join('')
						: undefined,
			},
		];
	});
	const bookmark = bookmarkNumbers(() => bookmarkedText(model, bookmarked));
	for (const [{ site, range }, text] of calculateFormText(fields, bookmark)) {
		if (!range) continue;
		const runs = site.paragraph.runs;
		runs[range.from] = { ...runs[range.from]!, text };
	}
}
