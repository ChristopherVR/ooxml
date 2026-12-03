import type { LayoutFragment, LayoutLine } from '../layout/result';
import type { PermissionRange } from '../form-field-model';
import type { PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { DocxPdfText } from './pdf-text';
import { inWordPdfPagePoints, wordPdfPx } from './pdf-units';
import { wordBaselinePx, wordPdfPageColumnPx, wordPdfPageRowPt } from './pdf-word-baseline';

const ROW_PX = 96 / 600;

type AuthoredFragment = LayoutFragment & { sourceStart: number; sourceEnd: number };

function edgeFragment(
	line: LayoutLine,
	position: number,
	opening: boolean,
): AuthoredFragment | undefined {
	const authored = line.fragments.filter(
		(fragment): fragment is AuthoredFragment =>
			fragment.sourceStart !== undefined &&
			fragment.sourceEnd !== undefined &&
			fragment.sourceEnd > fragment.sourceStart,
	);
	return (
		authored.find(({ sourceStart: start, sourceEnd: end }) =>
			opening ? position >= start && position < end : position > start && position <= end,
		) ?? (position <= (authored[0]?.sourceStart ?? 0) ? authored[0] : authored.at(-1))
	);
}

/** Paint the editable-range marks that Word leaves visible with restriction enforcement off. */
export function paintPermissionBrackets(
	page: PdfVectorPage,
	pageHeight: number,
	text: DocxPdfText,
	line: LayoutLine,
	x: number,
	y: number,
	ranges: readonly PermissionRange[],
	sourceLength: number,
	artifact: () => void,
): void {
	for (const range of ranges) {
		if (!range.fromPrevious) paintEdge(range.from, true);
		if (!range.toNext) paintEdge(range.to, false);
	}

	function paintEdge(position: number, opening: boolean): void {
		if (position < line.sourceStart || position > line.sourceEnd) return;
		if (line.sourceStart < line.sourceEnd) {
			if (opening && position === line.sourceEnd && position !== sourceLength) return;
			if (!opening && position === line.sourceStart && position !== 0) return;
		}
		const fragment = edgeFragment(line, position, opening);
		const anchor = fragment
			? fragment.xPx +
				text.caretOffset(
					fragment,
					position - fragment.sourceStart,
					fragment.sourceEnd - fragment.sourceStart,
				)
			: (line.trailingBreakMark?.xPx ?? line.textIndentPx ?? 0);
		// Word draws the bracket on the printer grid, with two-row strokes and five-column caps.
		const column = opening ? wordPdfPx(x + anchor) : Math.floor((x + anchor) / ROW_PX) * ROW_PX;
		const extraBelow = line.extraBelowPx ?? 0;
		const lineHeight = line.heightPx - extraBelow;
		const ascent = line.baselinePx ?? lineHeight * 0.8;
		const offset = fragment?.topPx ?? 0;
		const baseline = wordBaselinePx(y, lineHeight, ascent, (line.spaceAfterPx ?? 0) + extraBelow);
		const top = fragment
			? baseline - Math.floor((ascent - offset) / ROW_PX) * ROW_PX
			: wordPdfPx(y) + ROW_PX;
		const bottom = Math.max(
			top + 4 * ROW_PX,
			wordPdfPx(y + offset + (fragment?.boxHeightPx ?? lineHeight)),
		);
		const stroke = 2 * ROW_PX;
		const cap = 5 * ROW_PX;
		const left = column - (opening ? stroke : cap);
		artifact();
		inWordPdfPagePoints(page, pageHeight, () => {
			page.op('0.498 g');
			rectangle(left, top, left + cap, top + stroke);
			rectangle(left, bottom - stroke, left + cap, bottom);
			rectangle(column - stroke, top + stroke, column, bottom - stroke);
		});

		function rectangle(left: number, top: number, right: number, bottom: number): void {
			const columnPoint = (px: number) =>
				Math.fround(wordPdfPageColumnPx(px, page.width / 0.75) * 0.75);
			const rowPoint = (px: number) => Math.fround(wordPdfPageRowPt(px, pageHeight));
			const x1 = columnPoint(left);
			const y1 = rowPoint(bottom);
			const native = (value: number) => Number(value.toPrecision(5));
			page.rect(
				native(x1),
				native(y1),
				native(columnPoint(right) - x1),
				native(rowPoint(top) - y1),
			);
			page.op('f*');
		}
	}
}
