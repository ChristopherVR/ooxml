/**
 * The effect nodes one authored slot owns in an existing `p:timing` tree.
 *
 * A whole-shape effect is one `p:cTn`. A by-paragraph build is one `p:cTn`
 * per paragraph step, each aimed at its paragraphs through `p:txEl/p:pRg`,
 * all with the same shape and `@presetClass`. The surgical writer keys
 * effects by `spid:presetClass`, so it has to treat those steps as one set:
 * retime every step, delete every step, and rebuild the set when the build
 * changes shape (a different number of paragraphs, or a switch between a
 * whole-shape effect and a by-paragraph build).
 *
 * @module services/animation-timing-paragraph-sets
 */
import type { XmlObject } from '../types';
import { effectOwnershipKey } from './animation-timing-ownership';
import type { EffectNodeRef } from './animation-timing-tree';
import { removeEffectNode } from './animation-timing-tree';
import {
	type ParagraphRange,
	paragraphRangeOf,
	targetParagraphRange,
} from './animation-write-paragraph-build';

/**
 * Group effect nodes by ownership key. The first node for a key is always in
 * its set; later nodes join it only when the first is a paragraph step and
 * they are paragraph steps too, so two separate whole-shape effects of one
 * class keep their old behaviour (only the first is matched).
 */
export function indexEffectSets(refs: readonly EffectNodeRef[]): Map<string, EffectNodeRef[]> {
	const sets = new Map<string, EffectNodeRef[]>();
	for (const ref of refs) {
		if (!ref.spid) {
			continue;
		}
		const key = effectOwnershipKey(ref.spid, ref.presetClass);
		const set = sets.get(key);
		if (!set) {
			sets.set(key, [ref]);
			continue;
		}
		if (paragraphRangeOf(set[0]!.cTn) && paragraphRangeOf(ref.cTn)) {
			set.push(ref);
		}
	}
	return sets;
}

/** True when `refs` already have the layout `ranges` asks for (`undefined`: one whole-shape effect). */
export function effectSetMatches(
	refs: readonly EffectNodeRef[],
	ranges: readonly ParagraphRange[] | undefined,
): boolean {
	if (!ranges) {
		return refs.length === 1 && paragraphRangeOf(refs[0]!.cTn) === undefined;
	}
	if (refs.length !== ranges.length) {
		return false;
	}
	const current = refs
		.map((ref) => paragraphRangeOf(ref.cTn))
		.filter((range): range is ParagraphRange => range !== undefined)
		.sort((a, b) => a.start - b.start);
	return (
		current.length === ranges.length &&
		current.every(
			(range, index) => range.start === ranges[index]!.start && range.end === ranges[index]!.end,
		)
	);
}

/** Delete every node of a set. */
export function removeEffectSet(refs: readonly EffectNodeRef[]): void {
	for (const ref of refs) {
		removeEffectNode(ref);
	}
}

/**
 * Patch every node of a set in place with `update`, then point each one back
 * at its own paragraphs: rebuilding behaviours aims them at the whole shape.
 */
export function updateEffectSet(
	refs: readonly EffectNodeRef[],
	fallbackSpid: string,
	update: (cTn: XmlObject, spid: string) => void,
): void {
	for (const ref of refs) {
		const spid = ref.spid ?? fallbackSpid;
		const range = paragraphRangeOf(ref.cTn);
		update(ref.cTn, spid);
		if (range) {
			targetParagraphRange(ref.cTn, spid, range);
		}
	}
}
