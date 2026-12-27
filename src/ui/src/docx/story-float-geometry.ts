// Where a floating drawing of an open header or footer is on its page. Its editor draws it with the
// float styles of the editing surface, so the page's own copy, hidden meanwhile, can be out of date.
import type { DrawingBox } from 'ooxml-core/docx';
import { floatOrigin } from 'ooxml-core/docx/layout';
import type { EditorView } from 'prosemirror-view';
import { isFloat, parsePlacement } from './print-float-locate';

export interface FloatGeometry {
	box: DrawingBox;
	/** Where the placement's offsets are measured from. */
	origins: { x: number; y: number };
	paragraphY: number;
	margins: DrawingBox;
	pageBox: DrawingBox;
	sheet: HTMLElement;
}

/** The floating drawing at `pos` of `view`, an editor on a page; undefined anywhere else. */
export function storyFloatGeometry(view: EditorView, pos: number): FloatGeometry | undefined {
	const node = view.state.doc.nodeAt(pos);
	const sheet = view.dom.closest<HTMLElement>('.dve-print-page[data-margin-top]');
	const element = view.nodeDOM(pos);
	const block = view.nodeDOM(view.state.doc.resolve(pos).before());
	if (
		!node ||
		!isFloat(node) ||
		!sheet ||
		!(element instanceof HTMLElement) ||
		!(block instanceof HTMLElement)
	)
		return undefined;
	const page = sheet.getBoundingClientRect();
	const scale = page.width / (sheet.offsetWidth || page.width || 1) || 1;
	const onPage = (rect: DOMRect): DrawingBox => ({
		x: (rect.left - page.left) / scale,
		y: (rect.top - page.top) / scale,
		width: rect.width / scale,
		height: rect.height / scale,
	});
	const width = Number(node.attrs.widthPx);
	const height = Number(node.attrs.heightPx);
	// A turned shape's box on the screen is the one around it; the centre is the same in both.
	const around = onPage(element.getBoundingClientRect());
	const box = {
		x: around.x + (around.width - width) / 2,
		y: around.y + (around.height - height) / 2,
		width,
		height,
	};
	const paragraph = onPage(block.getBoundingClientRect());
	const column = onPage((block.closest('td, th') ?? view.dom).getBoundingClientRect());
	const [top = 0, right = 0, bottom = 0, left = 0] = ['Top', 'Right', 'Bottom', 'Left'].map(
		(side) => Number(sheet.dataset[`margin${side}`]) || 0,
	);
	const size = { widthPx: sheet.offsetWidth, heightPx: sheet.offsetHeight };
	const placement = parsePlacement(node.attrs.placement);
	const frame = floatOrigin(
		{
			partName: '',
			contentType: '',
			widthPx: width,
			heightPx: height,
			...(placement?.relativeFrom && { relativeFromH: placement.relativeFrom }),
			...(placement?.relativeFromV && { relativeFromV: placement.relativeFromV }),
		},
		{
			index: Number(sheet.dataset.pageIndex) || 0,
			sectionIndex: 0,
			pageInSection: 0,
			...size,
			marginTopPx: top,
			marginRightPx: right,
			marginBottomPx: bottom,
			marginLeftPx: left,
			columns: [],
		},
		{ xPx: column.x - left, widthPx: column.width },
		{ topPx: paragraph.y, heightPx: paragraph.height },
	);
	return {
		box,
		// An offset says where its frame starts, whichever frame that is.
		origins: {
			x:
				placement?.align || placement?.offsetXPercent !== undefined
					? frame.xPx
					: box.x - (placement?.offsetXPx ?? 0),
			y:
				placement?.alignV || placement?.offsetYPercent !== undefined
					? frame.yPx
					: box.y - (placement?.offsetYPx ?? 0),
		},
		paragraphY: paragraph.y,
		margins: {
			x: left,
			y: top,
			width: size.widthPx - left - right,
			height: size.heightPx - top - bottom,
		},
		pageBox: { x: 0, y: 0, width: size.widthPx, height: size.heightPx },
		sheet,
	};
}
