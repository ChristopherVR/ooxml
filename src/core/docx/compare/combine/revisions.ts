// What a combination reads from the tracked changes of its two inputs.
import { documentRevisionBlockLists } from '../../document-paragraphs';
import type { Block, DocumentModel, Paragraph, Revision, Table, TextRun } from '../../model';

type Tracked = Revision | undefined;

const isInsertion = (revision: Tracked): boolean =>
	revision?.kind === 'insert' || revision?.kind === 'moveTo';
export const isDeletion = (revision: Tracked): boolean =>
	revision?.kind === 'delete' || revision?.kind === 'moveFrom';

/** The insertion (or moved-to side of a move) a run belongs to, also when it was then deleted. */
export const insertionOf = (run: TextRun): Tracked =>
	isInsertion(run.revision) ? run.revision : run.insertion;

export const deletionOf = (run: TextRun): Tracked =>
	isDeletion(run.revision) ? run.revision : undefined;

/** A run's formatting change, inside an insertion or deletion or on its own. */
export const formatChangeOf = (run: TextRun): Tracked =>
	run.formatRevision ?? (run.revision?.kind === 'formatChange' ? run.revision : undefined);

export const markInsertionOf = (paragraph: Paragraph): Tracked =>
	isInsertion(paragraph.markRevision) ? paragraph.markRevision : paragraph.markInsertion;

const rowInserted = (table: Table, index: number): boolean =>
	table.rowProperties?.[index]?.revision?.kind === 'insert';

/** Every row is a tracked insertion: the table was not in the document the copies started from. */
export const isInsertedTable = (table: Table): boolean =>
	table.rows.length > 0 && table.rows.every((_, index) => rowInserted(table, index));

/** The rows of a table that are not tracked insertions. */
export const baseRowIndices = (table: Table): number[] =>
	table.rows.flatMap((_, index) => (rowInserted(table, index) ? [] : [index]));

/** A table before its own tracked insertions (rows and text), its deletions still there. */
export function baseTable(table: Table): Table {
	const kept = baseRowIndices(table);
	return {
		...table,
		rows: kept.map((index) =>
			table.rows[index]!.map((cell) => ({
				...cell,
				paragraphs: baseBlocks(cell.paragraphs).filter(
					(block): block is Paragraph => block.type === 'paragraph',
				),
			})),
		),
		...(table.rowProperties && {
			rowProperties: kept.map((index) => table.rowProperties![index] ?? {}),
		}),
	};
}

/**
 * A story as it was before its tracked insertions and deletions: what two reviewed copies of one
 * document have in common, whatever each reviewer changed.
 */
export function baseBlocks(blocks: readonly Block[]): Block[] {
	const base: Block[] = [];
	let open: TextRun[] = [];
	for (const [index, block] of blocks.entries()) {
		if (block.type === 'table') {
			if (!isInsertedTable(block)) base.push(baseTable(block));
			continue;
		}
		const runs = [...open, ...block.runs.filter((run) => !insertionOf(run))];
		// An inserted mark split one paragraph in two; the story's last mark always stays.
		if (index < blocks.length - 1 && markInsertionOf(block)) {
			open = runs;
			continue;
		}
		open = [];
		base.push({ ...block, runs });
	}
	return base;
}

const REVISION_KINDS: ReadonlySet<unknown> = new Set<Revision['kind']>([
	'insert',
	'delete',
	'moveFrom',
	'moveTo',
	'formatChange',
	'paragraphChange',
	'tableChange',
	'rowChange',
	'cellChange',
	'sectionChange',
	'cellInsert',
	'cellDelete',
	'cellMerge',
	'numberingChange',
]);

/**
 * A copy of a document's stories whose revision ids and move names cannot meet those of the other
 * document, so its tracked changes can be placed beside them. Saving numbers them again.
 */
export function isolateRevisions(model: DocumentModel): DocumentModel {
	const stories = structuredClone({
		blocks: model.blocks,
		...(model.sections && { sections: model.sections }),
		...(model.footnotes && { footnotes: model.footnotes }),
		...(model.endnotes && { endnotes: model.endnotes }),
	});
	const seen = new Set<object>();
	const pending: object[] = [stories];
	for (let value = pending.pop(); value; value = pending.pop()) {
		if (seen.has(value)) continue;
		seen.add(value);
		const revision = value as Partial<Revision>;
		if (
			typeof revision.id === 'string' &&
			typeof revision.author === 'string' &&
			REVISION_KINDS.has(revision.kind)
		) {
			revision.id = `original-${revision.id}`;
			if (revision.move) revision.move = { name: `original-${revision.move.name}` };
			continue;
		}
		for (const child of Object.values(value))
			if (child && typeof child === 'object' && !ArrayBuffer.isView(child))
				pending.push(child as object);
	}
	return { ...model, ...stories };
}

/**
 * Turns one side of a move whose other side the result does not show (both reviewers moved the
 * text, or one deleted what the other moved) into a plain insertion or deletion, in place.
 * Returns how many moves came apart.
 */
export function settleMoves(model: DocumentModel): number {
	const sides = new Map<string, Set<Revision['kind']>>();
	const holders: (TextRun | Paragraph)[] = [];
	const revisionOf = (holder: TextRun | Paragraph): Tracked =>
		'runs' in holder ? holder.markRevision : holder.revision;
	const visit = (blocks: readonly Block[]): void => {
		for (const block of blocks)
			if (block.type === 'table')
				for (const row of block.rows) for (const cell of row) visit(cell.paragraphs);
			else holders.push(block, ...block.runs);
	};
	for (const blocks of documentRevisionBlockLists(model)) visit(blocks);
	for (const holder of holders) {
		if ('runs' in holder) continue;
		const revision = holder.revision;
		if (!revision?.move) continue;
		const kinds = sides.get(revision.move.name) ?? new Set();
		sides.set(revision.move.name, kinds.add(revision.kind));
	}
	const settled = new Map<Revision, Revision>();
	const apart = new Set<string>();
	for (const holder of holders) {
		const revision = revisionOf(holder);
		const name = revision?.move?.name;
		if (!revision || name === undefined || sides.get(name)?.size === 2) continue;
		if (sides.has(name)) apart.add(name);
		let plain = settled.get(revision);
		if (!plain) {
			const { move: _move, ...rest } = revision;
			plain = { ...rest, kind: revision.kind === 'moveFrom' ? 'delete' : 'insert' };
			settled.set(revision, plain);
		}
		if ('runs' in holder) holder.markRevision = plain;
		else holder.revision = plain;
	}
	return apart.size;
}
