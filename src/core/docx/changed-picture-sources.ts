// Where the pictures of a paragraph whose image was changed (`sourcePartName`) were read from, when
// they are not simply the source's pictures in order: tracked changes keep the old picture beside
// the changed one, and copying the changed one gives its source several pictures.
import type { TextRun } from './model';
import { samePictureSource } from './inline-source';

export interface ChangedPictureSources {
	/** The source run each picture is written over; `undefined` for a picture of its own. */
	readonly sources: ReadonlyMap<number, number | undefined>;
	/** For a changed picture whose source another picture has: the source run to copy. */
	readonly copies: ReadonlyMap<number, number>;
}

/** The sources of the changed pictures in `runs` and of those that share their image. */
export function changedPictureSources(
	runs: readonly TextRun[],
	base: readonly TextRun[] | undefined,
): ChangedPictureSources | undefined {
	if (!base || !runs.some((run) => run.image?.sourcePartName)) return undefined;
	const sources = new Map<number, number | undefined>();
	const copies = new Map<number, number>();
	for (const [index, { image }] of runs.entries()) {
		if (!image?.sourcePartName || sources.has(index)) continue;
		const matching = (list: readonly TextRun[]) =>
			list.flatMap((run, at) => (samePictureSource(run.image, image) ? [at] : []));
		const group = matching(runs);
		const candidates = matching(base);
		if (group.length === candidates.length) {
			for (const [order, at] of group.entries()) sources.set(at, candidates[order]);
			continue;
		}
		const free = new Set(candidates);
		const named = (at: number, among: Iterable<number>) => {
			const name = runs[at]!.image!.drawingName;
			const found = name ? [...among].filter((of) => base[of]!.image!.drawingName === name) : [];
			return found.length === 1 ? found[0] : undefined;
		};
		const take = (at: number, source: number | undefined) => {
			sources.set(at, source);
			if (source !== undefined) free.delete(source);
		};
		// The pictures that show the source's image come first: they are the source's own.
		const changed = group.filter((at) => runs[at]!.image!.sourcePartName);
		const kept = group.filter((at) => !runs[at]!.image!.sourcePartName);
		const inOrder = kept.length === candidates.length;
		for (const [order, at] of kept.entries())
			take(at, inOrder ? candidates[order] : named(at, free));
		for (const list of [kept, changed])
			for (const at of list) {
				if (sources.get(at) !== undefined) continue;
				take(at, named(at, free) ?? (free.size === 1 ? [...free][0] : undefined));
				if (list !== changed || sources.get(at) !== undefined) continue;
				const copy =
					sources.get(at - 1) ??
					named(at, candidates) ??
					(candidates.length === 1 ? candidates[0] : undefined);
				if (copy !== undefined) copies.set(at, copy);
			}
	}
	return { sources, copies };
}
