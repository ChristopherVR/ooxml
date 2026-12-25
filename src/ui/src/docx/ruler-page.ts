import type { LayoutPageBox } from 'ooxml-core/docx/layout';
import type { RulerGeometry, VerticalRulerGeometry } from './ruler';

/**
 * The width, height and margins of a laid-out page for the rulers. A page keeps the margins of the
 * section it begins with; a later continuous section that shares it (`section`) has its own left
 * and right margins, read from where the layout put its columns.
 */
export function printedRulerPage(
	page: LayoutPageBox,
	section = page.sectionIndex,
): Pick<RulerGeometry, 'pageWidth' | 'marginLeft' | 'marginRight'> & VerticalRulerGeometry {
	const {
		widthPx: pageWidth,
		heightPx: pageHeight,
		marginLeftPx: marginLeft,
		marginRightPx: marginRight,
		marginTopPx: marginTop,
		marginBottomPx: marginBottom,
	} = page;
	const vertical = { pageHeight, marginTop, marginBottom };
	const columns =
		section === page.sectionIndex
			? []
			: page.columns.filter((column) => column.sectionIndex === section);
	if (!columns.length) return { pageWidth, marginLeft, marginRight, ...vertical };
	const start = Math.min(...columns.map((column) => column.xPx));
	const end = Math.max(...columns.map((column) => column.xPx + column.widthPx));
	return {
		pageWidth,
		marginLeft: marginLeft + start,
		marginRight: pageWidth - marginLeft - end,
		...vertical,
	};
}
