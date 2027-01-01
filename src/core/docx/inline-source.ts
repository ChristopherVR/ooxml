import { changedPictureSources } from './changed-picture-sources';
import type { InlineImage, TextRun } from './model';

/**
 * Whether two pictures were read from the same image of the same part, by relationship id and part
 * name: ids alone are local to a part, so a picture pasted from a header may share one with the
 * body's. A picture whose image was changed names the part it was read with in `sourcePartName`.
 */
export function samePictureSource(a: InlineImage | undefined, b: InlineImage | undefined): boolean {
	return (
		!!a?.partName &&
		!!b?.partName &&
		a.relId === b.relId &&
		(a.sourcePartName ?? a.partName) === (b.sourcePartName ?? b.partName)
	);
}

/** What says that a drawing is unchanged, whatever the order of its values; `undefined` is no value. */
export const drawingKey = (image: InlineImage) =>
	JSON.stringify(
		Object.entries(image)
			.filter(([, value]) => value !== undefined)
			.sort(),
	);

export function inlineSourceLookup(
	runs: TextRun[],
	base: TextRun[] | undefined,
	changed = changedPictureSources(runs, base),
): (index: number) => number | undefined {
	const usedPictures = new Set<number>();
	const usedDrawings = new Set<number>();
	/** Drawings without a media part (shapes, text boxes, charts), in order, model and source. */
	const drawingsOf = (list: readonly TextRun[]) =>
		list.flatMap((each, at) =>
			each.image && !each.image.partName && !each.image.ink && !each.image.sourceXml ? [at] : [],
		);
	const drawings = drawingsOf(runs);
	const sourceDrawings = drawingsOf(base ?? []);
	/**
	 * The source of a drawing without a media part: the one its model is unchanged from, the one at
	 * its place, else the one at its rank among the drawings. Text typed before it moves it along the
	 * runs, and matching it by position gave it another run's source (77: the save was refused).
	 */
	const drawingSource = (index: number): number | undefined => {
		const key = drawingKey(runs[index]!.image!);
		const free = (at: number) => sourceDrawings.includes(at) && !usedDrawings.has(at);
		const same = (at: number) => free(at) && drawingKey(base![at]!.image!) === key;
		let at = same(index) ? index : sourceDrawings.find(same);
		if (at === undefined && free(index)) at = index;
		if (at === undefined && drawings.length === sourceDrawings.length) {
			const ranked = sourceDrawings[drawings.indexOf(index)];
			if (ranked !== undefined && free(ranked)) at = ranked;
		}
		if (at === undefined) return base?.[index]?.image ? undefined : index;
		usedDrawings.add(at);
		return at;
	};
	/** A copy of ink is matched once: the second drawing gets a part of its own. */
	const usedInk = new Set<number>();
	return (index) => {
		const run = runs[index]!;
		// A drawing a comparison carried over from the other document has no source here.
		if (run.image?.sourceXml) return undefined;
		if (run.ruby) {
			const match = base?.findIndex((source) => source.ruby?.sourceXml === run.ruby?.sourceXml);
			return match !== undefined && match >= 0 ? match : undefined;
		}
		if (base?.[index]?.ruby && !run.image && !run.equation) return undefined;
		if (run.equation)
			return base?.findIndex(
				(source) =>
					source.equation?.omml === run.equation?.omml &&
					source.equation?.display === run.equation?.display,
			);
		// Ink has no media. Match the stroke by its relationship so a drawing inserted
		// before the stroke never takes its markup.
		const ink = run.image?.ink;
		if (ink) {
			const at = ink.relId
				? (base ?? []).findIndex(
						(source, at) => source.image?.ink?.relId === ink.relId && !usedInk.has(at),
					)
				: -1;
			if (at < 0) return undefined;
			usedInk.add(at);
			return at;
		}
		// Another drawing where ink was takes none of its markup; text keeps its own match.
		if (run.image && base?.[index]?.image?.ink) return undefined;
		if (run.image && !run.image.partName) return drawingSource(index);
		if (!run.image?.partName) return index;
		if (changed?.sources.has(index)) return changed.sources.get(index);
		let candidates = (base ?? []).flatMap((source, at) =>
			samePictureSource(source.image, run.image) ? [at] : [],
		);
		if (candidates.length > 1) {
			const remaining = runs.filter((current) => samePictureSource(current.image, run.image));
			// Inspect Document drops every hidden copy. Match the visible originals in order
			// so a surviving picture never inherits a hidden twin's markup.
			if (remaining.length < candidates.length && remaining.every(({ image }) => !image?.hidden))
				candidates = candidates.filter((at) => !base?.[at]?.image?.hidden);
			// Otherwise the source of a removed copy is ambiguous. Never guess which XML to keep.
			if (remaining.length !== candidates.length)
				throw new Error(
					'Cannot safely match pictures sharing the same media after their count changes. The original DOCX package remains unchanged.',
				);
		}
		const source = candidates.find((at) => !usedPictures.has(at));
		if (source !== undefined) usedPictures.add(source);
		return source;
	};
}
