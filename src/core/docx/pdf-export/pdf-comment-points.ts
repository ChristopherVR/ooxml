/**
 * Comments anchored at a point (a collapsed comment, or one in an empty paragraph) have no text
 * for the layout to paint, so their balloon and PDF note are anchored where the point falls
 * between the painted fragments of its paragraph box, or at the box's end.
 */
import { isCommentPoint } from '../comment-points';
import type { Paragraph } from '../model';
import { reviewSourceLength, type LayoutFragment, type LayoutParagraphBox } from '../layout/index';

interface Point {
	offset: number;
	ids: readonly string[];
}

/** Where a point is drawn: page pixels of its line. */
export interface PointAnchor {
	x: number;
	top: number;
	height: number;
}

export class DocxPdfCommentPoints {
	#pending: Point[] = [];
	#end = Infinity;
	#last: PointAnchor | undefined;

	/** A paragraph box starts: its points, by source offset. */
	begin(paragraph: Paragraph | undefined, box: LayoutParagraphBox, start: PointAnchor): void {
		this.#pending = [];
		this.#last = start;
		const first = box.lines[0]?.sourceStart ?? 0;
		this.#end = box.lines.at(-1)?.sourceEnd ?? Infinity;
		let offset = 0;
		for (const run of paragraph?.runs ?? []) {
			if (isCommentPoint(run) && offset >= first)
				this.#pending.push({ offset, ids: run.commentIds! });
			offset += reviewSourceLength(run);
		}
	}

	/** The points before the end of `fragment`, at their place in it, as `fragment` is drawn. */
	fragment(
		fragment: LayoutFragment,
		x: number,
		top: number,
		height: number,
	): [PointAnchor, readonly string[]][] {
		const start = fragment.sourceStart;
		const end = fragment.sourceEnd;
		this.#last = { x: x + fragment.widthPx, top, height };
		if (start === undefined || end === undefined) return [];
		const due = this.#pending.filter((point) => point.offset < end);
		if (!due.length) return [];
		this.#pending = this.#pending.filter((point) => point.offset >= end);
		return due.map((point) => {
			const share =
				end > start ? Math.min(1, Math.max(0, (point.offset - start) / (end - start))) : 0;
			return [{ x: x + fragment.widthPx * share, top, height }, point.ids];
		});
	}

	/** The box ends: the points left in it, at the end of its last line. */
	end(): [PointAnchor, readonly string[]][] {
		const anchor = this.#last;
		const due = this.#pending.filter((point) => point.offset <= this.#end);
		this.#pending = [];
		return anchor ? due.map((point) => [anchor, point.ids]) : [];
	}
}
