import { mapBlockParagraphs } from '../document-paragraphs';
import type { Block, Paragraph, Revision, TextRun } from '../model';
import type { CompareContext } from './context';
import { moveRevision, withMoveFormat } from './move-format';
import { isAtomicRun } from './tokens';

/** Words of a tracked span, so spacing at its edges does not hide a move. */
const spanWords = (text: string): string[] => text.match(/[\p{L}\p{N}][\p{L}\p{M}\p{N}]*/gu) ?? [];

/** Moved text shorter than this many words is left as a deletion and an insertion. */
const MIN_MOVE_WORDS = 3;

/** A run of one tracked insertion or deletion inside a paragraph. */
interface Span {
	paragraph: Paragraph;
	start: number;
	end: number;
	kind: 'insert' | 'delete';
	key: string;
	/** Its rank among the spans, in document order. */
	order: number;
}

/**
 * Whether the comparison recorded a revision itself. A combination keeps its inputs' own changes,
 * which are never turned into moves.
 */
type RecordedHere = (revision: Revision) => boolean;
const everything: RecordedHere = () => true;

/** Each paragraph's maximal runs of one insertion or deletion, in document order. */
function trackedSpans(blocks: Block[], recorded: RecordedHere): Span[] {
	const spans: Span[] = [];
	mapBlockParagraphs(blocks, (paragraph) => {
		let start = 0;
		while (start < paragraph.runs.length) {
			const revision = paragraph.runs[start]!.revision;
			let end = start + 1;
			while (end < paragraph.runs.length && paragraph.runs[end]!.revision === revision) end++;
			const kind = revision?.kind;
			if ((kind === 'insert' || kind === 'delete') && !revision!.move && recorded(revision!)) {
				const text = paragraph.runs
					.slice(start, end)
					.map((run) => run.text)
					.join('');
				spans.push({
					paragraph,
					start,
					end,
					kind,
					key: spanWords(text).join(' '),
					order: spans.length,
				});
			}
			start = end;
		}
		return paragraph;
	});
	return spans;
}

const blank = (run: TextRun) => !isAtomicRun(run) && !run.text.trim();

/** Splits a span's runs into leading spacing, the moved text and trailing spacing. */
function trimEdges(runs: TextRun[]): [TextRun[], TextRun[], TextRun[]] {
	const core = runs.map((run) => ({ ...run }));
	const lead: TextRun[] = [];
	const trail: TextRun[] = [];
	while (core.length && blank(core[0]!)) lead.push(core.shift()!);
	while (core.length && blank(core.at(-1)!)) trail.unshift(core.pop()!);
	const first = core[0];
	const space = first && !isAtomicRun(first) ? /^\s+/.exec(first.text)?.[0] : undefined;
	if (first && space) {
		lead.push({ ...first, text: space });
		first.text = first.text.slice(space.length);
	}
	const last = core.at(-1);
	const end = last && !isAtomicRun(last) ? last.text.slice(last.text.trimEnd().length) : undefined;
	if (last && end) {
		trail.unshift({ ...last, text: end });
		last.text = last.text.slice(0, -end.length);
	}
	return [lead, core, trail];
}

const whole = (span: Span) => span.start === 0 && span.end === span.paragraph.runs.length;

/** Only spacing between the span and the start (or end) of its paragraph. */
const atStart = (span: Span) => span.paragraph.runs.slice(0, span.start).every(blank);
const atEnd = (span: Span) => span.paragraph.runs.slice(span.end).every(blank);

/**
 * Whether Word 16's Compare records this pair as a move. Within a paragraph it does. Between two
 * paragraphs it does only when the moved-to text starts its paragraph (a whole paragraph
 * included), or ends it while the moved-from text started its own: text moved between the
 * middles of two paragraphs, or from the end of one to the end of another, stays a deletion and
 * an insertion.
 */
const recordedByWord = (from: Span, to: Span) =>
	from.paragraph === to.paragraph || atStart(to) || (atEnd(to) && atStart(from));

/** Next to each other: in one paragraph, or as a whole paragraph replaced by the next one. */
const adjacent = (a: Span, b: Span) =>
	a.paragraph === b.paragraph
		? a.end === b.start || b.end === a.start
		: Math.abs(a.order - b.order) === 1 && whole(a) && whole(b);

/**
 * Deleted and inserted texts with the same words (at least three), each paired once in document
 * order; a deletion next to an insertion of the same words is a replacement, not a move. Only the
 * pairs Word records ({@link recordedByWord}) unless `all` is set.
 */
export function movePairs(
	blocks: Block[],
	all = false,
	recorded: RecordedHere = everything,
): [Span, Span][] {
	const spans = trackedSpans(blocks, recorded).filter(
		(span) => span.key.split(' ').length >= MIN_MOVE_WORDS,
	);
	const inserts = spans.filter((span) => span.kind === 'insert');
	const used = new Set<Span>();
	const pairs: [Span, Span][] = [];
	for (const from of spans) {
		if (from.kind !== 'delete') continue;
		const to = inserts.find(
			(span) =>
				!used.has(span) &&
				span.key === from.key &&
				!adjacent(from, span) &&
				(all || recordedByWord(from, span)),
		);
		if (!to) continue;
		used.add(to);
		pairs.push([from, to]);
	}
	return pairs;
}

/**
 * Records text of at least three words deleted in one place and inserted with the same words in
 * another as a move (`w:moveFrom`/`w:moveTo` with move ranges), where Word does with
 * `CompareMoves` (or everywhere with `all`). Spacing at either edge stays a plain deletion or
 * insertion; repeated texts pair in order; a moved text that was reformatted keeps `w:rPrChange`
 * on its moved-to side.
 */
export function markTextMoves(
	blocks: Block[],
	context: CompareContext,
	all = false,
	recorded: RecordedHere = everything,
): Block[] {
	const replaced = new Map<Paragraph, Map<number, { end: number; runs: TextRun[] }>>();
	const replace = (span: Span, runs: TextRun[]) => {
		const byStart = replaced.get(span.paragraph) ?? new Map();
		byStart.set(span.start, { end: span.end, runs });
		replaced.set(span.paragraph, byStart);
	};
	for (const [from, to] of movePairs(blocks, all, recorded)) {
		const name = context.blockId();
		const side = (span: Span, kind: 'moveFrom' | 'moveTo') => {
			const [lead, core, trail] = trimEdges(span.paragraph.runs.slice(span.start, span.end));
			const revision: Revision = core[0]!.revision!;
			const moved = moveRevision(revision, kind, name, '-' + kind);
			return { lead, core: core.map((run) => ({ ...run, revision: moved })), trail };
		};
		const a = side(from, 'moveFrom');
		const b = side(to, 'moveTo');
		replace(from, [...a.lead, ...a.core, ...a.trail]);
		replace(to, [...b.lead, ...withMoveFormat(a.core, b.core, context), ...b.trail]);
	}
	if (!replaced.size) return blocks;
	return mapBlockParagraphs(blocks, (paragraph) => {
		const byStart = replaced.get(paragraph);
		if (!byStart) return paragraph;
		const runs: TextRun[] = [];
		for (let index = 0; index < paragraph.runs.length;) {
			const change = byStart.get(index);
			if (change) {
				runs.push(...change.runs);
				index = change.end;
			} else runs.push(paragraph.runs[index++]!);
		}
		return { ...paragraph, runs };
	});
}
