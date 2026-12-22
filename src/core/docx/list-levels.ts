import type { NumberingCatalog, NumberingLevelDefinition } from './numbering-model';
import { resolveNumberingLevel } from './numbering-parse';

/**
 * The levels of list `numId` of one part, for a list of its own in another; undefined without any.
 * The styles there keep their own lists, and a picture bullet shows its character: `lossy` then.
 */
export function levelsForCopy(
	lists: NumberingCatalog,
	numId: number,
): { levels: NumberingLevelDefinition[]; lossy: boolean } | undefined {
	let lossy = false;
	const levels: NumberingLevelDefinition[] = [];
	for (let at = 0; at < 9; at++) {
		const level = resolveNumberingLevel(lists, String(numId), at);
		if (!level) continue;
		const { paragraphStyleId: _style, pictureBulletId, ...own } = level;
		lossy ||= pictureBulletId !== undefined;
		levels.push(own);
	}
	return levels.length ? { levels, lossy } : undefined;
}
