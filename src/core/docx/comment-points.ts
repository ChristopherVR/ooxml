// Comment anchors that no commented text in their paragraph stands for: a collapsed comment (its
// `w:commentRangeStart` and `w:commentRangeEnd` side by side), and the edge of a range that starts
// after a paragraph's text, ends before it, or sits in an empty paragraph. The model holds each as
// a zero-width "point" run, `{ text: '', commentIds: [id] }` (the editor's `commentPoint` node), at
// the anchor's character position, so the writer can put the anchor back there.
import type { Paragraph, TextRun } from './model';
import { getW, named, type XmlElement } from './xml';

/** The paragraphs whose source holds a comment's reference run, which the model leaves out. */
const referenced = new WeakSet<Paragraph>();
export const noteCommentReference = (paragraph: Paragraph) => void referenced.add(paragraph);
/** Whether a loaded paragraph holds a comment's reference mark, with or without commented text. */
export const holdsCommentReference = (paragraph: Paragraph) => referenced.has(paragraph);

const EDGE = Symbol('comment anchor');
type EdgeRun = TextRun & { [EDGE]?: string };

/** The run the parser puts where it reads a comment range's start or end. */
export function commentEdgeRun(id: string): TextRun {
	return { text: '', commentIds: [id], [EDGE]: id } as EdgeRun;
}

/** Whether the parser put this run at a comment anchor (spreads keep the tag). */
export function isCommentEdgeRun(run: TextRun): boolean {
	return (run as EdgeRun)[EDGE] !== undefined;
}

/** A zero-width point of one or more comments, with no content of its own. */
export function isCommentPoint(run: TextRun): boolean {
	if (run.text !== '' || !run.commentIds?.length) return false;
	for (const key in run) if (key !== 'text' && key !== 'commentIds') return false;
	return true;
}

/** The runs without the parser's anchor runs, as the paragraph's source slots hold them. */
export function withoutCommentEdges(runs: readonly TextRun[]): TextRun[] {
	return runs.filter((run) => !isCommentEdgeRun(run));
}

/**
 * Keeps, for each comment, the first anchor run of a paragraph in which no other run carries the
 * comment, as a point; every other anchor run goes, since the commented text beside it already
 * places that edge.
 */
export function resolveCommentEdges(runs: readonly TextRun[]): TextRun[] {
	const covered = new Set<string>();
	for (const run of runs)
		if (!isCommentEdgeRun(run)) for (const id of run.commentIds ?? []) covered.add(id);
	const kept = new Set<string>();
	const result: TextRun[] = [];
	for (const run of runs) {
		const id = (run as EdgeRun)[EDGE];
		if (id === undefined) result.push(run);
		else if (!covered.has(id) && !kept.has(id)) {
			kept.add(id);
			result.push({ text: '', commentIds: [id] });
		}
	}
	return result;
}

/** The paragraph's runs without comment points, as its source slots hold them. */
export function withoutCommentPoints(paragraph: Paragraph): Paragraph {
	if (!paragraph.runs.some(isCommentPoint)) return paragraph;
	return { ...paragraph, runs: paragraph.runs.filter((run) => !isCommentPoint(run)) };
}

/**
 * Opens or closes a comment range whose anchor sits between blocks (Word closes a comment on a
 * whole table after the table), so the blocks inside the range carry the comment.
 */
export function trackBlockCommentAnchor(element: XmlElement, open: string[] | undefined): boolean {
	const start = named(element, 'commentRangeStart');
	if (!start && !named(element, 'commentRangeEnd')) return false;
	const id = getW(element, 'id');
	if (id === undefined || !open) return true;
	if (start) open.push(id);
	else if (open.includes(id)) open.splice(open.indexOf(id), 1);
	return true;
}
