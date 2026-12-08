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

function moveParagraph(paragraph: Paragraph, kind: 'moveFrom' | 'moveTo', name: string): Paragraph {
	const move = (revision: Revision): Revision => ({ ...revision, kind, move: { name } });
	return {
		...paragraph,
		markRevision: move(paragraph.markRevision!),
		runs: paragraph.runs.map((run) => ({ ...run, revision: move(run.revision!) })),
	};
}

/** Display unchanged whole-paragraph replacements as moves when the source and target are unique. */
export function markParagraphMoves(
	original: Block[],
	revised: Block[],
	result: Block[],
	context: CompareContext,
): Block[] {
	const deleted = new Map<string, { paragraph: Paragraph; index: number }>();
	const inserted = new Map<string, { paragraph: Paragraph; index: number }>();
	for (const [index, block] of result.entries()) {
		if (!wholeText(block)) continue;
		const kind = block.markRevision?.kind;
		if (
			(kind !== 'insert' && kind !== 'delete') ||
			block.runs.some((run) => run.revision?.kind !== kind)
		)
			continue;
		const byKind = kind === 'delete' ? deleted : inserted;
		const key = textOf(block);
		if (byKind.has(key)) return result;
		byKind.set(key, { paragraph: block, index });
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
		changes.set(from.index, moveParagraph(from.paragraph, 'moveFrom', name));
		changes.set(to.index, moveParagraph(to.paragraph, 'moveTo', name));
	}
	return changes.size ? result.map((block, index) => changes.get(index) ?? block) : result;
}
