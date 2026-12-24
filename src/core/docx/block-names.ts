// The ids of blocks (`p0`, `t3-r0c1p0`) are their places in the file that was read, so the same
// paragraph has another id in the next version of the file. An editor that keeps showing a document
// while versions of it arrive gives the blocks of a version the ids they have in that document.
import type { Block, DocumentModel } from './model';
import { packageContextOf } from './save-context';

/** Calls `visit` for each paragraph and table of `blocks`, those in cells and nested tables too. */
export function forEachBlock(blocks: readonly Block[], visit: (block: Block) => void): void {
	const pending: Block[] = [...blocks].reverse();
	for (let block = pending.pop(); block; block = pending.pop()) {
		visit(block);
		if (block.type === 'table')
			for (const row of block.rows)
				for (const cell of row) pending.push(...cell.paragraphs, ...(cell.sourceBlocks ?? []));
	}
}

function rename(model: DocumentModel, names: ReadonlyMap<string, string>): void {
	const nameOf = (id: string) => names.get(id) ?? id;
	// A cell holds its paragraphs twice: as they are, and among the tables nested in it.
	const seen = new Set<object>();
	forEachBlock(model.blocks, (block) => {
		if (seen.has(block)) return;
		seen.add(block);
		const { id } = block;
		block.id = nameOf(id);
		if (block.type !== 'paragraph') return;
		// A field is known by its paragraph: `p4:field-0`.
		for (const run of block.runs)
			if (run.fieldInstanceId?.startsWith(`${id}:`) && !seen.has(run)) {
				seen.add(run);
				run.fieldInstanceId = nameOf(id) + run.fieldInstanceId.slice(id.length);
			}
	});
	for (const section of model.sections ?? [])
		if (section.endsAtBlockId !== undefined) section.endsAtBlockId = nameOf(section.endsAtBlockId);
	const info = model.packageInformation;
	if (info?.collapsedHeadings) info.collapsedHeadings = info.collapsedHeadings.map(nameOf);
}

/**
 * Gives blocks of a document that was just loaded, and is not in use yet, other ids: `names` from
 * the id read to the id wanted. It changes `model` itself and what saves compare it with, so a
 * save still finds each block in the file. Two blocks must not get one id.
 */
export function renameBlocks(model: DocumentModel, names: ReadonlyMap<string, string>): void {
	rename(model, names);
	const base = packageContextOf(model)?.base;
	if (base && base !== model) rename(base, names);
}
