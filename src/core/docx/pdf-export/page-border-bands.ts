import type { PageBorders } from '../section-model';
import type { PageBorderFrame } from './page-border-rect';

export interface PageBorderBand extends PageBorderFrame {
	grey: number;
}

/** Word's four-sided 3-D page border uses three contiguous bands and overlapping corner joins. */
export function beveledPageBorderBands(
	borders: PageBorders,
	rect: PageBorderFrame,
): PageBorderBand[] | undefined {
	const sizes = [borders.top, borders.left, borders.bottom, borders.right];
	const styles = ['threeDEmboss', 'threeDEmboss', 'threeDEngrave', 'threeDEngrave'];
	const size = borders.top?.sizeEighthPoints ?? 4;
	if (
		borders.offsetFrom === 'text' ||
		sizes.some(
			(side, i) =>
				!side ||
				side.style !== styles[i] ||
				(side.sizeEighthPoints ?? 4) !== size ||
				side.color ||
				side.themeColor,
		)
	)
		return undefined;
	const tick = 72 / 600;
	const rows = (px: number) => Math.floor((px * 600) / 96 + 1e-9);
	const band = Math.max(1, Math.floor(size / (tick * 8)));
	const full = band * 3;
	const left = rows(rect.leftPx);
	const top = rows(rect.topPx);
	// The far edge uses the inclusive 600 DPI sheet bounds.
	const right = rows(rect.leftPx + rect.widthPx) + 1;
	const bottom = rows(rect.topPx + rect.heightPx) + 1;
	if (right - left < 2 * full || bottom - top < 2 * full) return undefined;
	const result: PageBorderBand[] = [];
	const px = (rows: number) => (rows * 96) / 600;
	const fill = (grey: number, x: number, y: number, width: number, height: number) => {
		result.push({ grey, leftPx: px(x), topPx: px(y), widthPx: px(width), heightPx: px(height) });
	};
	const bands = (draw: (inset: number, grey: number) => void) => {
		for (const [index, grey] of [0.753, 0.376, 0].entries()) {
			draw(band * index, grey);
		}
	};
	const corner = (onLeft: boolean, onTop: boolean) =>
		bands((inset, grey) => {
			const x = onLeft ? left : right;
			const size = full - inset;
			const verticalX = onLeft ? x + inset : x - inset - band;
			const horizontalX = onLeft ? x + inset : x - full;
			fill(grey, verticalX, onTop ? top + inset : bottom - full, band, size);
			fill(grey, horizontalX, onTop ? top + inset : bottom - inset - band, size, band);
		});
	const horizontal = (onTop: boolean) =>
		bands((inset, grey) =>
			fill(
				grey,
				left + full,
				onTop ? top + inset : bottom - inset - band,
				right - left - 2 * full,
				band,
			),
		);
	const vertical = (onLeft: boolean) =>
		bands((inset, grey) =>
			fill(
				grey,
				onLeft ? left + inset : right - inset - band,
				top + full,
				band,
				bottom - top - 2 * full,
			),
		);
	corner(true, true);
	horizontal(true);
	corner(false, true);
	vertical(true);
	vertical(false);
	corner(true, false);
	horizontal(false);
	corner(false, false);
	return result;
}
