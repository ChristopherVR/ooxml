import type { Block, Paragraph } from '../model';
import { PARAGRAPH_FORMAT_KEYS } from '../restore-paragraph-format';
import type { CompareContext } from './context';
import { moveRevision, withMoveFormat } from './move-format';
import { movePairs } from './text-moves';
import { isAtomicRun } from './tokens';

const textOf = (paragraph: Paragraph) => paragraph.runs.map((run) => run.text).join('');

function wholeText(block: Block): block is Paragraph {
	return (
		block.type === 'paragraph' &&
		block.runs.length > 0 &&
		block.runs.every((run) => !isAtomicRun(run) && !run.commentIds?.length) &&
		Boolean(textOf(block).trim()) &&
		!block.bookmarks?.length &&
		!block.bookmarkAnchors &&
		!block.sourceParagraphPropertiesXml?.includes(':sectPr') &&
		!block.permissions?.length &&
		!block.contentControl &&
		!block.numbering
	);
}

function moveParagraph(
	paragraph: Paragraph,
	kind: 'moveFrom' | 'moveTo',
	name: string,
	includeParagraphMark: boolean,
): Paragraph {
	return {
		...paragraph,
		...(includeParagraphMark && {
			markRevision: moveRevision(paragraph.markRevision!, kind, name),
		}),
		runs: paragraph.runs.map((run) => ({
			...run,
			revision: moveRevision(run.revision!, kind, name),
		})),
	};
}

type TrackedParagraph = { paragraph: Paragraph; index: number };
type Tracked = Map<string, TrackedParagraph[]>;
const count = (tracked: Tracked) =>
	[...tracked.values()].reduce((sum, list) => sum + list.length, 0);
const add = (tracked: Tracked, entry: TrackedParagraph) => {
	const key = textOf(entry.paragraph);
	tracked.set(key, [...(tracked.get(key) ?? []), entry]);
};

function hasWholeRunRevision(paragraph: Paragraph, kind: 'insert' | 'delete'): boolean {
	return paragraph.runs.every((run) => run.revision?.kind === kind);
}

/**
 * Compare tracks a trailing insert/delete using the previous paragraph's mark, not the final
 * paragraph's mark. Detect just one move touching that boundary, in otherwise unchanged body
 * text. The ordinary mark revisions must remain separate so Accept/Reject preserves the break.
 */
function trailingMove(
	result: Block[],
	deleted: Tracked,
	inserted: Tracked,
): { kind: 'insert' | 'delete'; entry: TrackedParagraph } | undefined {
	const index = result.length - 1;
	const paragraph = result[index];
	const preceding = result[index - 1];
	if (
		!paragraph ||
		!preceding ||
		!wholeText(paragraph) ||
		!wholeText(preceding) ||
		paragraph.markRevision ||
		paragraph.markInsertion ||
		paragraph.formatRevision ||
		preceding.markInsertion ||
		preceding.formatRevision ||
		preceding.runs.some((run) => run.revision)
	)
		return undefined;
	const kind = preceding.markRevision?.kind;
	if ((kind !== 'insert' && kind !== 'delete') || !hasWholeRunRevision(paragraph, kind))
		return undefined;
	const own = kind === 'insert' ? inserted : deleted;
	const other = kind === 'insert' ? deleted : inserted;
	const match = other.get(textOf(paragraph))?.[0];
	if (
		own.size ||
		count(other) !== 1 ||
		!match ||
		result.some(
			(block, i) =>
				i !== index &&
				i !== index - 1 &&
				i !== match.index &&
				(!wholeText(block) ||
					block.markRevision ||
					block.markInsertion ||
					block.formatRevision ||
					block.runs.some((run) => run.revision)),
		)
	)
		return undefined;
	return { kind, entry: { paragraph, index } };
}

/**
 * Records whole paragraphs deleted in one place and inserted elsewhere with the same text as
 * moves, as Word does with `CompareMoves`: paragraphs whose text repeats pair in order, and a
 * moved paragraph that was also reformatted keeps `w:rPrChange` and `w:pPrChange` on its
 * moved-to side.
 */
export function markParagraphMoves(
	original: Block[],
	revised: Block[],
	result: Block[],
	context: CompareContext,
): Block[] {
	const deleted: Tracked = new Map();
	const inserted: Tracked = new Map();
	for (const [index, block] of result.entries()) {
		if (!wholeText(block)) continue;
		const kind = block.markRevision?.kind;
		if ((kind !== 'insert' && kind !== 'delete') || !hasWholeRunRevision(block, kind)) continue;
		add(kind === 'delete' ? deleted : inserted, { paragraph: block, index });
	}
	const trailing = trailingMove(result, deleted, inserted);
	if (trailing) add(trailing.kind === 'delete' ? deleted : inserted, trailing.entry);
	if (!deleted.size || !inserted.size) return result;
	const safeOriginal = new Set(original.filter(wholeText).map(textOf));
	const safeRevised = new Set(revised.filter(wholeText).map(textOf));
	const changes = new Map<number, Paragraph>();
	for (const [text, sources] of deleted) {
		const targets = inserted.get(text) ?? [];
		if (!safeOriginal.has(text) || !safeRevised.has(text)) continue;
		for (const [n, from] of sources.entries()) {
			const to = targets[n];
			if (!to || Math.abs(from.index - to.index) < 2) continue;
			const source = context.deletedParagraphs.get(from.paragraph.id);
			// Without the original paragraph its properties cannot be recorded as `w:pPrChange`.
			if (
				!source &&
				PARAGRAPH_FORMAT_KEYS.some(
					(key) => JSON.stringify(from.paragraph[key]) !== JSON.stringify(to.paragraph[key]),
				)
			)
				continue;
			const name = context.blockId();
			changes.set(from.index, moveParagraph(from.paragraph, 'moveFrom', name, !trailing));
			const moved = moveParagraph(to.paragraph, 'moveTo', name, !trailing);
			const formatRevision = source && context.paragraphFormat(source, to.paragraph);
			changes.set(to.index, {
				...moved,
				runs: withMoveFormat(from.paragraph.runs, moved.runs, context),
				...(formatRevision && { formatRevision }),
			});
		}
	}
	return changes.size ? result.map((block, index) => changes.get(index) ?? block) : result;
}

/**
 * Whether the compared body still shows moved text (three words or more) that Word records as a
 * move (or any moved text, with `all`) as a deletion and an insertion.
 */
export const hasUnrecordedMoves = (
	blocks: Block[],
	all = false,
	recorded?: Parameters<typeof movePairs>[2],
): boolean => movePairs(blocks, all, recorded).length > 0;
