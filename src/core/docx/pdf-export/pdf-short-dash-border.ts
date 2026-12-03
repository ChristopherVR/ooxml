import type { PdfImageResource, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutBorder } from '../layout/input';
import { cssRgba } from './pdf-css-color';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import { wordPdfBoxOriginPx, wordPdfPageColumnPx, wordPdfPageRowPt } from './pdf-word-baseline';

const devicePixel = 96 / 600;
const toRows = (px: number) => Math.round(px / devicePixel);
const pdfNumber = (value: number) => Number(value.toPrecision(5));
const pdfExtent = (a: number, b: number) => pdfNumber(Math.fround(b) - Math.fround(a));

interface ShortDashEdge {
	/** Endpoints along the stroke, in device rows or columns. */
	start: number;
	end: number;
	/** The left or top edge of the stroke, on the perpendicular axis. */
	across: number;
}

/**
 * Word repeats short dashes as image masks sampled at 200 dpi from the page's 600 dpi grid.
 * A repeat is four stroke widths of ink plus one of space, phased from the page origin.
 */
export function paintShortDashCellBorder(
	page: PdfVectorPage,
	pageHeight: number,
	side: 'top' | 'right',
	border: LayoutBorder | undefined,
	adjacent: LayoutBorder | undefined,
	cell: { columnX: number; x: number; y: number; width: number; height: number },
): boolean {
	if (!border?.shortDash) return false;
	const color = cssRgba(border.color);
	const strokePx = wordPdfBorderPx(border.widthPx);
	const stroke = toRows(strokePx);
	// The 12 pt maximum for a Word line border also bounds the raster tile size.
	if (!(stroke >= 1 && stroke <= 100) || !color || color.a !== 1) return false;
	const { columnX, x, y, width, height } = cell;
	const column = (x: number) => toRows(wordPdfBoxOriginPx(columnX) + wordPdfPx(x - columnX));
	const top = toRows(wordPdfBoxOriginPx(y));
	const cornerPx = adjacent ? wordPdfBorderPx(adjacent.widthPx) : 0;
	const vertical = side === 'right';
	const edge: ShortDashEdge = vertical
		? {
				start: top + toRows(cornerPx),
				end: toRows(y + height),
				across: column(x + width - strokePx / 2),
			}
		: { start: column(x), end: column(x + width - cornerPx / 2), across: top };
	const { start, end, across } = edge;
	if (!(end > start)) return false;

	const rgb = [color.r, color.g, color.b].map((channel) => Math.round(channel * 255));
	const pageX = (col: number) => wordPdfPageColumnPx(col * devicePixel, page.width / 0.75) * 0.75;
	const pageY = (row: number) => wordPdfPageRowPt(row * devicePixel, pageHeight);
	const along = vertical ? pageY : pageX;
	const cross = vertical ? pageX : pageY;
	const crossStart = cross(across);
	const crossEnd = cross(across + stroke);
	const period = stroke * 5;
	const samplesAcross = Math.max(1, Math.floor(stroke / 3));
	const ink = stroke * 4;
	// The vertical mask is sampled down the page, so its half-row offset has the opposite sign.
	const phase = (((start % period) + period) % period) + (vertical ? -0.5 : 0.5);
	const mask = (length: number): PdfImageResource => {
		const samplesAlong = Math.max(1, Math.floor(length / 3));
		const width = vertical ? samplesAcross : samplesAlong;
		const height = vertical ? samplesAlong : samplesAcross;
		const alpha = new Uint8Array(width * height);
		const data = new Uint8Array(alpha.length * 3);
		for (let row = 0; row < height; row++) {
			for (let col = 0; col < width; col++) {
				const i = row * width + col;
				const sample = vertical ? row : col;
				alpha[i] = (phase + period + (sample * length) / samplesAlong) % period < ink ? 255 : 0;
				data.set(rgb, i * 3);
			}
		}
		return { width, height, data, alpha: { data: alpha } };
	};
	const tile = mask(period);
	const first = start < 0 ? start + Math.floor(-start / period) * period : start;
	const limit = Math.min(end, toRows(vertical ? pageHeight : page.width / 0.75));
	inWordPdfPagePoints(page, pageHeight, () => {
		for (let pos = first; pos < limit; pos += period) {
			const count = Math.min(period, end - pos);
			const p = along(pos);
			const q = along(pos + count);
			const left = vertical ? crossStart : p;
			const right = vertical ? crossEnd : q;
			const top = vertical ? p : crossStart;
			const bottom = vertical ? q : crossEnd;
			page.save();
			page.concat([
				pdfExtent(left, right),
				0,
				0,
				pdfExtent(bottom, top),
				pdfNumber(left),
				pdfNumber(bottom),
			]);
			page.drawImage(count === period ? tile : mask(count));
			page.restore();
		}
	});
	return true;
}
