import type { Block, SectionProperties } from '../model';
import type { CompareContext } from './context';

/**
 * The sections of both documents in the order of the result, one entry per result section:
 * `before` and `after` hold the same section for a break only one document has.
 */
export interface SectionAlignment {
	before: SectionProperties[];
	after: SectionProperties[];
	/** Entries for a break only the original has: shown deleted with the original's section. */
	carried: Set<number>;
	/** Entries for a break only the revised document has: shown inserted. */
	added: Set<number>;
}

/**
 * Pairs the sections of the two documents by their section-break paragraph marks, as Word does
 * (the final sections pair with each other). A break whose mark matched a paragraph of the other
 * document that ends no section cannot be shown, since a paragraph's properties cannot track
 * an added or removed section: that revised paragraph is named in `force`, to be compared again
 * shown inserted whole. Gives nothing when the breaks already pair one for one, or when a
 * break ends on something the result cannot carry (a table).
 */
export function alignSections(
	original: SectionProperties[] | undefined,
	revised: SectionProperties[] | undefined,
	blocks: Block[],
	context: CompareContext,
): { alignment?: SectionAlignment; force: string[] } {
	const before = original ?? [];
	const after = revised ?? [];
	const force: string[] = [];
	if (!before.length || !after.length) return { force };
	const revisedEnds = new Map(
		after.slice(0, -1).map((section) => [section.endsAtBlockId, section]),
	);
	const deleted = new Map(
		[...context.deletedParagraphs].map(([result, paragraph]) => [paragraph.id, result]),
	);
	const pairedBy = new Map<string, SectionProperties>();
	const carriedAt = new Map<string, SectionProperties>();
	for (const section of before.slice(0, -1)) {
		const match = context.pairedMarks.get(section.endsAtBlockId);
		const result = deleted.get(section.endsAtBlockId);
		if (match && revisedEnds.has(match)) pairedBy.set(match, section);
		else if (match) force.push(match);
		else if (result) carriedAt.set(result, { ...section, endsAtBlockId: result });
		else return { force: [] };
	}
	if (!carriedAt.size && pairedBy.size === revisedEnds.size && !force.length) return { force };
	const top = new Map(blocks.map((block) => [block.id, block]));
	for (const id of revisedEnds.keys()) {
		if (pairedBy.has(id)) continue;
		const block = top.get(id);
		if (block?.type !== 'paragraph') return { force: [] };
		if (block.markRevision?.kind !== 'insert') force.push(id);
	}
	if (force.length) return { force };
	const alignment: SectionAlignment = {
		before: [],
		after: [],
		carried: new Set(),
		added: new Set(),
	};
	for (const block of blocks) {
		const ended = revisedEnds.get(block.id);
		const carried = carriedAt.get(block.id);
		const section = ended ?? carried;
		if (!section) continue;
		const index = alignment.after.length;
		const paired = ended && pairedBy.get(block.id);
		alignment.before.push(paired || section);
		alignment.after.push(section);
		if (carried) alignment.carried.add(index);
		else if (!paired) alignment.added.add(index);
	}
	alignment.before.push(before.at(-1)!);
	alignment.after.push(after.at(-1)!);
	if (
		alignment.carried.size !== carriedAt.size ||
		alignment.after.length - alignment.carried.size !== after.length
	)
		return { force: [] };
	return { alignment, force };
}
