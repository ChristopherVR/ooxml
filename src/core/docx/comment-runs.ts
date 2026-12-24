// The formatted text of a comment (`Comment.displayRuns`), apart from any file format: what a run
// can say, and the check of runs that another editor wrote.
import { editedTextRuns } from './edit-text-runs';
import { isWordNavigableHref } from './hyperlink';
import type { Comment, CommentDisplayRun } from './model';

const FLAGS = ['bold', 'italic', 'underline', 'strike'] as const;
const UNDERLINES: readonly unknown[] = ['double', 'dotted', 'dashed', 'wavy'];
const ALIGNMENTS: readonly unknown[] = ['subscript', 'superscript'];
const MAX_RUNS = 20_000;

/** The run `value` holds: its text, the formats a comment has and a link that may be followed. */
function checkedRun(value: unknown): CommentDisplayRun | undefined {
	const run = value as Record<string, unknown> | null;
	if (typeof run?.text !== 'string') return undefined;
	const checked: CommentDisplayRun = { text: run.text };
	for (const flag of FLAGS) if (run[flag] === true) checked[flag] = true;
	if (checked.underline && UNDERLINES.includes(run.underlineStyle))
		checked.underlineStyle = run.underlineStyle as NonNullable<CommentDisplayRun['underlineStyle']>;
	if (ALIGNMENTS.includes(run.verticalAlign))
		checked.verticalAlign = run.verticalAlign as NonNullable<CommentDisplayRun['verticalAlign']>;
	if (isWordNavigableHref(run.link)) checked.link = run.link;
	return checked;
}

/** The runs `value` holds and nothing else of it, or undefined when it is no list of runs. */
export function checkedCommentRuns(value: unknown): CommentDisplayRun[] | undefined {
	if (!Array.isArray(value) || value.length > MAX_RUNS) return undefined;
	const runs = value.map(checkedRun);
	return runs.every((run) => run !== undefined) ? runs : undefined;
}

/** What a new comment with `text` keeps of `runs`: nothing when they are not that text, formatted. */
export function newCommentFormat(
	text: string,
	runs: readonly CommentDisplayRun[] | undefined,
): Pick<Comment, 'displayRuns' | 'linksEdited'> {
	const displayRuns = runs && checkedCommentRuns(runs);
	if (!displayRuns || commentRunsText(displayRuns) !== text) return {};
	if (!displayRuns.some((run) => Object.keys(run).length > 1)) return {};
	return {
		displayRuns,
		...(displayRuns.some((run) => run.link) && { linksEdited: true as const }),
	};
}

/** The part of `runs` from `start` to `end`, in characters of all their text. */
export function sliceCommentRuns(
	runs: readonly CommentDisplayRun[],
	start: number,
	end: number,
): CommentDisplayRun[] {
	const found: CommentDisplayRun[] = [];
	let offset = 0;
	for (const run of runs) {
		const text = run.text.slice(Math.max(0, start - offset), Math.max(0, end - offset));
		if (text) found.push({ ...run, text });
		offset += run.text.length;
		if (offset >= end) break;
	}
	return found;
}

/** The text of `runs` in one piece. */
export const commentRunsText = (runs: readonly CommentDisplayRun[]): string =>
	runs.map((run) => run.text).join('');

/** Whether two runs look the same. */
export const sameCommentFormat = (
	left: Omit<CommentDisplayRun, 'text'>,
	right: Omit<CommentDisplayRun, 'text'>,
): boolean =>
	FLAGS.every((flag) => Boolean(left[flag]) === Boolean(right[flag])) &&
	left.underlineStyle === right.underlineStyle &&
	left.verticalAlign === right.verticalAlign;

/** `runs` with their text changed to `text`; what is typed at an edge of a link stays outside it. */
export function editedCommentRuns(
	runs: readonly CommentDisplayRun[],
	text: string,
): CommentDisplayRun[] {
	const places = runs.flatMap((run) => {
		if (!run.link) return [run];
		const { link: _link, ...plain } = run;
		return [{ ...plain, text: '' }, run, { ...plain, text: '' }];
	});
	const values = editedTextRuns(
		places.map((run) => run.text),
		text,
		places.map((run) => run.link),
	);
	return places.map((run, index) => ({ ...run, text: values[index]! })).filter((run) => run.text);
}
