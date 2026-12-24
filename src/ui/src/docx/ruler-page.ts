import type { LayoutPageBox } from 'ooxml-core/docx/layout';
import type { RulerGeometry } from './ruler';

/**
 * The width and margins of a laid-out page for the ruler. A page keeps the margins of the section it
 * begins with; a later continuous section that shares it (`section`) has its own, read from where
 * the layout put its columns.
 */
export function printedRulerPage(
	page: LayoutPageBox,
	section = page.sectionIndex,
): Pick<RulerGeometry, 'pageWidth' | 'marginLeft' | 'marginRight'> {
	const { widthPx: pageWidth, marginLeftPx: marginLeft, marginRightPx: marginRight } = page;
	const columns =
		section === page.sectionIndex
			? []
			: page.columns.filter((column) => column.sectionIndex === section);
	if (!columns.length) return { pageWidth, marginLeft, marginRight };
	const start = Math.min(...columns.map((column) => column.xPx));
	const end = Math.max(...columns.map((column) => column.xPx + column.widthPx));
	return {
		pageWidth,
		marginLeft: marginLeft + start,
		marginRight: pageWidth - marginLeft - end,
	};
}
