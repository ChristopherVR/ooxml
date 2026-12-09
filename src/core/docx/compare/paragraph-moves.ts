import type { Block, Paragraph, Revision } from '../model';
import { DIRECT_RUN_PROPERTY_KEYS } from '../run-formatting';
import { PARAGRAPH_FORMAT_KEYS } from '../restore-paragraph-format';
import type { CompareContext } from './context';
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

function textCounts(blocks: Block[]): Map<string, number> {
	const counts = new Map<string, number>();
	for (const block of blocks) {
		if (block.type !== 'paragraph') continue;
		const text = textOf(block);
		counts.set(text, (counts.get(text) ?? 0) + 1);
	}
	return counts;
}

const appearance = (paragraph: Paragraph) =>
	JSON.stringify(
		paragraph.runs.map((run) => [
			run.text,
			...DIRECT_RUN_PROPERTY_KEYS.map((key) => run[key] ?? null),
		]),
	);

function moveParagraph(
	paragraph: Paragraph,
	kind: 'moveFrom' | 'moveTo',
	name: string,
	includeParagraphMark: boolean,
): Paragraph {
	const move = (revision: Revision): Revision => ({ ...revision, kind, move: { name } });
	return {
		...paragraph,
		...(includeParagraphMark && { markRevision: move(paragraph.markRevision!) }),
		runs: paragraph.runs.map((run) => ({ ...run, revision: move(run.revision!) })),
	};
}

type TrackedParagraph = { paragraph: Paragraph; index: number };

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
	deleted: Map<string, TrackedParagraph>,
	inserted: Map<string, TrackedParagraph>,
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
	const match = other.get(textOf(paragraph));
	if (
		own.size ||
		other.size !== 1 ||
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

/** Display unchanged whole-paragraph replacements as moves when the source and target are unique. */
export function markParagraphMoves(
	original: Block[],
	revised: Block[],
	result: Block[],
	context: CompareContext,
): Block[] {
	const deleted = new Map<string, TrackedParagraph>();
	const inserted = new Map<string, TrackedParagraph>();
	for (const [index, block] of result.entries()) {
		if (!wholeText(block)) continue;
		const kind = block.markRevision?.kind;
		if ((kind !== 'insert' && kind !== 'delete') || !hasWholeRunRevision(block, kind)) continue;
		const byKind = kind === 'delete' ? deleted : inserted;
		const key = textOf(block);
		if (byKind.has(key)) return result;
		byKind.set(key, { paragraph: block, index });
	}
	const trailing = trailingMove(result, deleted, inserted);
	if (trailing) {
		const { kind, entry } = trailing;
		(kind === 'delete' ? deleted : inserted).set(textOf(entry.paragraph), entry);
	}
	if (!deleted.size || !inserted.size) return result;
	const oldCounts = textCounts(original);
	const newCounts = textCounts(revised);
	const safeOriginal = new Set(original.filter(wholeText).map(textOf));
	const safeRevised = new Set(revised.filter(wholeText).map(textOf));
	const changes = new Map<number, Paragraph>();
	for (const [text, from] of deleted) {
		const to = inserted.get(text);
		if (
			!to ||
			oldCounts.get(text) !== 1 ||
			!safeOriginal.has(text) ||
			!safeRevised.has(text) ||
			newCounts.get(text) !== 1 ||
			Math.abs(from.index - to.index) < 2 ||
			appearance(from.paragraph) !== appearance(to.paragraph) ||
			PARAGRAPH_FORMAT_KEYS.some(
				(key) => JSON.stringify(from.paragraph[key]) !== JSON.stringify(to.paragraph[key]),
			)
		)
			continue;
		const name = context.blockId();
		changes.set(from.index, moveParagraph(from.paragraph, 'moveFrom', name, !trailing));
		changes.set(to.index, moveParagraph(to.paragraph, 'moveTo', name, !trailing));
	}
	return changes.size ? result.map((block, index) => changes.get(index) ?? block) : result;
}

/** Words of a tracked span, so spacing at its edges does not hide a move. */
const spanWords = (text: string) => text.match(/[\p{L}\p{N}][\p{L}\p{M}\p{N}]*/gu) ?? [];

/**
 * Whether the compared body still shows the same text of at least three words both deleted and
 * inserted (in paragraphs or table cells): moved text that was not recorded as a move.
 */
export function hasUnrecordedMoves(blocks: Block[]): boolean {
	const spans = { insert: new Set<string>(), delete: new Set<string>() };
	const collect = (paragraph: Paragraph) => {
		let kind: 'insert' | 'delete' | undefined;
		let text = '';
		const flush = () => {
			const words = spanWords(text);
			if (kind && words.length >= 3) spans[kind].add(words.join(' '));
			kind = undefined;
			text = '';
		};
		for (const run of paragraph.runs) {
			const next = run.revision?.kind;
			if (next !== 'insert' && next !== 'delete') {
				flush();
				continue;
			}
			if (next !== kind) flush();
			kind = next;
			text += run.text;
		}
		flush();
	};
	const visit = (list: Block[]) => {
		for (const block of list)
			if (block.type === 'paragraph') collect(block);
			else for (const row of block.rows) for (const cell of row) visit(cell.paragraphs);
	};
	visit(blocks);
	for (const text of spans.delete) if (spans.insert.has(text)) return true;
	return false;
}
