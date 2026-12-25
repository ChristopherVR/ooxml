import type { LayoutPageBox } from 'ooxml-core/docx/layout';
import type { RulerBand } from '../chrome/ruler';
import type { RulerGeometry, VerticalRulerGeometry } from './ruler';

function columnGutters(
	columns: readonly { xPx: number; widthPx: number }[],
	marginLeft: number,
): RulerBand[] {
	if (columns.length < 2) return [];
	const sorted = [...columns].sort((a, b) => a.xPx - b.xPx);
	const bands: RulerBand[] = [];
	for (let i = 0; i < sorted.length - 1; i++) {
		const left = sorted[i]!;
		const right = sorted[i + 1]!;
		const gapStart = left.xPx + left.widthPx;
		const gapWidth = right.xPx - gapStart;
		if (gapWidth > 0) bands.push({ start: marginLeft + gapStart, width: gapWidth, kind: 'gutter' });
	}
	return bands;
}

/**
 * The width, height, margins and column gutters of a laid-out page for the rulers. A page keeps
 * the margins of the section it begins with; a later continuous section that shares it (`section`)
 * has its own left and right margins, read from where the layout put its columns.
 */
export function printedRulerPage(
	page: LayoutPageBox,
	section = page.sectionIndex,
): Pick<RulerGeometry, 'pageWidth' | 'marginLeft' | 'marginRight' | 'bands'> &
	VerticalRulerGeometry {
	const {
		widthPx: pageWidth,
		heightPx: pageHeight,
		marginLeftPx: marginLeft,
		marginRightPx: marginRight,
		marginTopPx: marginTop,
		marginBottomPx: marginBottom,
	} = page;
	const vertical = { pageHeight, marginTop, marginBottom };
	const sectionColumns = page.columns.filter(
		(column) => (column.sectionIndex ?? page.sectionIndex) === section,
	);
	const bands = columnGutters(sectionColumns, marginLeft);
	const columns = section === page.sectionIndex ? [] : sectionColumns;
	if (!columns.length)
		return {
			pageWidth,
			marginLeft,
			marginRight,
			...vertical,
			...(bands.length ? { bands } : {}),
		};
	const start = Math.min(...columns.map((column) => column.xPx));
	const end = Math.max(...columns.map((column) => column.xPx + column.widthPx));
	return {
		pageWidth,
		marginLeft: marginLeft + start,
		marginRight: pageWidth - marginLeft - end,
		...vertical,
		...(bands.length ? { bands } : {}),
	};
}
