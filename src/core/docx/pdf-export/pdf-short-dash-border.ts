import type { PdfImageResource, PdfVectorPage } from '../../pdf/write/pdf-vector';
import type { LayoutBorder } from '../layout/input';
import { cssRgba } from './pdf-css-color';
import { inWordPdfPagePoints, wordPdfBorderPx, wordPdfPx } from './pdf-units';
import { wordPdfBoxOriginPx, wordPdfPageColumnPx, wordPdfPageRowPt } from './pdf-word-baseline';

const devicePixel = 96 / 600;
const toRows = (px: number) => Math.round(px / devicePixel);
const pdfNumber = (value: number) => Number(value.toPrecision(5));
const pdfExtent = (a: number, b: number) => pdfNumber(Math.fround(b) - Math.fround(a));

/**
 * Word repeats short dashes as image masks sampled at 200 dpi from the page's 600 dpi grid.
 * A repeat is four stroke widths of ink plus one of space, phased from the page origin.
 */
export function paintShortDashTopBorder(
	page: PdfVectorPage,
	border: LayoutBorder | undefined,
	right: LayoutBorder | undefined,
	pageHeight: number,
	columnX: number,
	x: number,
	y: number,
	width: number,
): boolean {
	if (!border?.shortDash) return false;
	const stroke = toRows(wordPdfBorderPx(border.widthPx));
	const color = cssRgba(border.color);
	// The 12 pt maximum for a Word line border also bounds the raster tile size.
	if (!(stroke >= 1 && stroke <= 100) || !color || color.a !== 1) return false;
	const rgb = [color.r, color.g, color.b].map((channel) => Math.round(channel * 255));
	const column = wordPdfBoxOriginPx(columnX);
	const left = toRows(column + wordPdfPx(x - columnX));
	const rightInset = right ? wordPdfBorderPx(right.widthPx) / 2 : 0;
	const end = toRows(column + wordPdfPx(x + width - rightInset - columnX));
	if (!(end > left)) return false;
	const top = wordPdfBoxOriginPx(y);
	const topPt = wordPdfPageRowPt(top, pageHeight);
	const bottomPt = wordPdfPageRowPt(top + stroke * devicePixel, pageHeight);
	const pageX = (col: number) => wordPdfPageColumnPx(col * devicePixel, page.width / 0.75) * 0.75;
	const period = stroke * 5;
	const tileWidth = Math.max(1, Math.floor(period / 3));
	const tileHeight = Math.max(1, Math.floor(stroke / 3));
	const ink = stroke * 4;
	const phase = ((left % period) + period) % period;
	const mask = (length: number, samples: number): PdfImageResource => {
		const alpha = new Uint8Array(samples * tileHeight);
		const data = new Uint8Array(alpha.length * 3);
		for (let row = 0; row < tileHeight; row++) {
			for (let col = 0; col < samples; col++) {
				const i = row * samples + col;
				alpha[i] = (phase + (col * length) / samples + 0.5) % period < ink ? 255 : 0;
				data.set(rgb, i * 3);
			}
		}
		return { width: samples, height: tileHeight, data, alpha: { data: alpha } };
	};
	const tile = mask(period, tileWidth);
	const first = left < 0 ? left + Math.floor(-left / period) * period : left;
	const limit = Math.min(end, toRows(page.width / 0.75));
	inWordPdfPagePoints(page, pageHeight, () => {
		for (let start = first; start < limit; start += period) {
			const count = Math.min(period, end - start);
			const image = count === period ? tile : mask(count, Math.max(1, Math.floor(count / 3)));
			const startPt = pageX(start);
			page.save();
			page.concat([
				pdfExtent(startPt, pageX(start + count)),
				0,
				0,
				pdfExtent(bottomPt, topPt),
				pdfNumber(startPt),
				pdfNumber(bottomPt),
			]);
			page.drawImage(image);
			page.restore();
		}
	});
	return true;
}
