import type { IdSource } from '../opc/reproducible';
import type { DocPrIdAllocator } from './docpr-ids';
import type { DocumentModel } from './model';
import type { PackageContext } from './parse';
import { bodyIndex, type BodyIndex } from './save-body-index';
import { changedBlocks, spliceBody, type SpliceWrite } from './save-body-splice';
import type { ApplyModelResult } from './write';

/**
 * An id source that can take back what it handed out since a mark: an abandoned attempt gives its
 * ids back, so the save that follows draws exactly the ids it would have drawn without it.
 */
export class ReplayableIds implements IdSource {
	private readonly returned: number[] = [];
	private readonly drawn: number[] = [];

	constructor(private readonly source: IdSource) {}

	next(): number {
		const value = this.returned.length ? this.returned.shift()! : this.source.next();
		this.drawn.push(value);
		return value;
	}

	mark(): number {
		return this.drawn.length;
	}

	rollback(mark: number): void {
		this.returned.unshift(...this.drawn.splice(mark));
	}
}

export interface SplicedBody {
	xml: string;
	result: ApplyModelResult;
}

/** Tests turn splicing off to compare its output with the full save's, and count splices. */
export const bodySplicing = { enabled: true, spliced: 0 };

/** The body index when a save of `model` may splice its body (see `save-body-splice.ts`). */
export function spliceIndex(
	binding: PackageContext | undefined,
	hasCopies: boolean,
	hasSavedTextBody: boolean,
): BodyIndex | null {
	return bodySplicing.enabled && binding && !hasCopies && !hasSavedTextBody
		? bodyIndex(binding)
		: null;
}

/**
 * Writes the body by splicing, trying `preferred` (the model with fresh computed field results)
 * first and `model` when its write fails, as the full save does. Returns undefined, with the
 * drawing ids and the id source as they were, when the full save must write the body instead.
 */
export function trySplice(
	binding: PackageContext,
	index: BodyIndex,
	candidates: readonly DocumentModel[],
	docPrIds: DocPrIdAllocator,
	ids: ReplayableIds,
	write: SpliceWrite,
): SplicedBody | undefined {
	for (const drawingId of index.drawingIds) docPrIds.reserve(drawingId);
	for (const candidate of candidates) {
		const changed = changedBlocks(candidate, binding.base, index);
		if (!changed) return undefined;
		const restore = docPrIds.checkpoint();
		const mark = ids.mark();
		try {
			const spliced = spliceBody(binding, index, candidate, changed, write);
			if (spliced) {
				bodySplicing.spliced++;
				return spliced;
			}
			restore();
			ids.rollback(mark);
			return undefined;
		} catch {
			// The full save tries the next model the same way.
			restore();
			ids.rollback(mark);
		}
	}
	return undefined;
}
