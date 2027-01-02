import { measuredBorderWidth } from './print-border-width';
import {
	borderShadowRects,
	cellTextFrameTransform,
	cellVerticalOffset,
	spacedFrameBox,
} from 'ooxml-core/docx/layout';
import type {
	LayoutBorder,
	LayoutCellGeometry,
	LayoutParagraphBox,
	LayoutTableBox,
	LayoutTableRowBox,
} from 'ooxml-core/docx/layout';

const cssBorder = (border: LayoutBorder | undefined) =>
	border ? `${border.widthPx}px ${border.style} ${border.color}` : '';

/** Word centres a vertical cell border a quarter point right of its gridline (as the PDF export). */
const BORDER_CENTRE_PX = 0.32;

/** A vertical cell border drawn about its gridline, above the cells' shading and below text. */
function verticalRule(border: LayoutBorder, gridlinePx: number, heightPx: number): HTMLElement {
	const rule = document.createElement('div');
	rule.className = 'dve-print-cell-rule';
	rule.setAttribute('aria-hidden', 'true');
	const css = cssBorder(border);
	const width = measuredBorderWidth(css, border.widthPx);
	Object.assign(rule.style, {
		position: 'absolute',
		top: '0px',
		left: `${gridlinePx + BORDER_CENTRE_PX - width / 2}px`,
		width: '0px',
		height: `${heightPx}px`,
		borderLeft: css,
		pointerEvents: 'none',
		zIndex: '1',
	});
	return rule;
}

/** The table's own borders and shading along a row with cell spacing, around and behind its cells. */
function spacedTableFrame(
	frame: NonNullable<LayoutTableRowBox['frame']>,
	heightPx: number,
): HTMLElement {
	const { xPx, widthPx } = spacedFrameBox(frame);
	const element = document.createElement('div');
	element.className = 'dve-print-table-frame';
	element.setAttribute('aria-hidden', 'true');
	Object.assign(element.style, {
		position: 'absolute',
		boxSizing: 'border-box',
		left: `${xPx}px`,
		top: '0px',
		width: `${widthPx}px`,
		height: `${heightPx}px`,
		borderTop: cssBorder(frame.borders.top),
		borderRight: cssBorder(frame.borders.right),
		borderBottom: cssBorder(frame.borders.bottom),
		borderLeft: cssBorder(frame.borders.left),
		background: frame.shading ?? '',
		pointerEvents: 'none',
	});
	return element;
}

/** Rows without geometry (engine-level input) share the table width evenly. */
function geometryOf(row: LayoutTableRowBox, index: number, widthPx: number): LayoutCellGeometry {
	const given = row.geometry?.[index];
	if (given) return given;
	const share = widthPx / Math.max(1, row.cells.length);
	return {
		xPx: share * index,
		widthPx: share,
		paddingLeftPx: 0,
		paddingRightPx: 0,
		contentHeightPx: 0,
	};
}

/**
 * Draws one table fragment: cells at their grid positions with shading and the document's
 * borders (no gridlines, as Word prints), content inset by cell margins and aligned vertically.
 * Each cell draws its top and left edges; the last cell of a row adds its right edge and the
 * fragment's last row its bottom, so shared edges are drawn once.
 */
export function renderTable(
	box: LayoutTableBox,
	columnWidthPx: number,
	renderParagraph: (paragraph: LayoutParagraphBox, contentXPx: number) => HTMLElement | null,
	/** Where the left edge of the space the table is placed in is on the page. */
	originXPx = 0,
): HTMLElement {
	const table = document.createElement('div');
	table.className = 'dve-print-block dve-print-table';
	table.setAttribute('role', 'table');
	table.style.top = `${box.yPx}px`;
	table.style.height = `${box.heightPx}px`;
	if (box.widthPx !== undefined) table.style.width = `${box.widthPx}px`;
	if (box.xPx) table.style.left = `${box.xPx}px`;
	box.rows.forEach((row, rowIndex) => {
		const { frame } = row;
		const rowEl = document.createElement('div');
		rowEl.className = 'dve-print-row';
		rowEl.setAttribute('role', 'row');
		rowEl.style.top = `${row.yPx}px`;
		rowEl.style.height = `${row.heightPx}px`;
		if (row.repeated) rowEl.dataset.repeated = 'true';
		const lastRow = rowIndex === box.rows.length - 1;
		rowEl.style.isolation = 'isolate';
		const frameLayers: HTMLElement[] = [];
		const rules: HTMLElement[] = [];
		if (frame) rowEl.append(spacedTableFrame(frame, row.heightPx));
		// In reading order in the DOM: the first cell of a right-to-left table is the last drawn one.
		const cells = [...row.cells.entries()];
		if (box.mirrored) cells.reverse();
		cells.forEach(([cellIndex, paragraphs]) => {
			const geometry = geometryOf(row, cellIndex, columnWidthPx);
			// With cell spacing the cell is a box inside the row, with all its borders in it.
			const spaced = geometry.box;
			const cellTop = spaced?.topPx ?? 0;
			const cellHeight = spaced?.heightPx ?? row.heightPx;
			const cell = document.createElement('div');
			cell.className = 'dve-print-cell';
			if (geometry.mergeOriginId) cell.dataset.mergeOrigin = geometry.mergeOriginId;
			if (paragraphs[0]) cell.dataset.tableCellParagraph = paragraphs[0].blockId;
			cell.setAttribute('role', 'cell');
			Object.assign(cell.style, {
				left: `${geometry.xPx}px`,
				width: `${geometry.widthPx}px`,
				height: `${cellHeight}px`,
			});
			if (spaced) cell.style.top = `${cellTop}px`;
			if (geometry.shading) cell.style.background = geometry.shading;
			const borders = geometry.borders;
			if (borders?.right?.shadow || borders?.bottom?.shadow) {
				for (const rect of borderShadowRects(borders, geometry.widthPx, cellHeight)) {
					const strip = document.createElement('div');
					strip.className = 'dve-print-cell-shadow';
					strip.setAttribute('aria-hidden', 'true');
					Object.assign(strip.style, {
						position: 'absolute',
						left: `${geometry.xPx + rect.xPx}px`,
						top: `${cellTop + rect.yPx}px`,
						width: `${rect.widthPx}px`,
						height: `${rect.heightPx}px`,
						backgroundColor: rect.color,
						pointerEvents: 'none',
						zIndex: '1',
					});
					rules.push(strip);
				}
			}
			const lastCell = cellIndex === row.cells.length - 1;
			// A cell that a merge above covers draws nothing.
			const drawn = spaced && !spaced.heightPx ? undefined : borders;
			cell.style.borderTop = cssBorder(drawn?.top);
			if (lastRow || spaced) cell.style.borderBottom = cssBorder(drawn?.bottom);
			if (spaced) {
				cell.style.borderLeft = cssBorder(drawn?.left);
				cell.style.borderRight = cssBorder(drawn?.right);
			} else {
				// Vertical borders are drawn about the gridlines, so they cost the cell no room.
				if (borders?.left) rules.push(verticalRule(borders.left, geometry.xPx, row.heightPx));
				if (lastCell && borders?.right)
					rules.push(verticalRule(borders.right, geometry.xPx + geometry.widthPx, row.heightPx));
			}
			const left = measuredBorderWidth(cssBorder(borders?.left), borders?.left?.widthPx ?? 0);
			const right =
				lastCell || spaced
					? measuredBorderWidth(cssBorder(borders?.right), borders?.right?.widthPx ?? 0)
					: 0;
			// The page position of the cell's text area: where the PDF export puts it too.
			const contentX =
				originXPx +
				(box.xPx ?? 0) +
				geometry.xPx +
				(geometry.borderInsetsReserved ? 0 : (borders?.left?.widthPx ?? 0)) +
				geometry.paddingLeftPx;
			// The content is placed from inside the cell's own CSS borders.
			const topBorder = measuredBorderWidth(cssBorder(borders?.top), borders?.top?.widthPx ?? 0);
			const fromTop = topBorder + cellTop;
			const reserved = geometry.borderInsetsReserved;
			const fromLeft = spaced ? -left : reserved ? 0 : left;
			const fromRight = spaced ? -right : reserved ? 0 : right;
			const content = document.createElement('div');
			content.className = 'dve-print-cell-content';
			content.style.zIndex = '2';
			const offset = cellVerticalOffset(geometry, row.heightPx);
			// Text of a vertical merge sits below this row's box (aligned across the merge, or taller than the first row): let it show, above the rows below.
			if (geometry.mergeRows && geometry.mergeRows > 1) {
				cell.style.overflow = 'visible';
				rowEl.style.zIndex = '1';
			}
			Object.assign(content.style, {
				left: `${geometry.paddingLeftPx + fromLeft}px`,
				right: `${geometry.paddingRightPx + fromRight}px`,
				top: `${offset - fromTop}px`,
			});
			const rotation = geometry.textRotation;
			if (rotation) {
				Object.assign(content.style, {
					left: `${rotation.xPx - (spaced ? left : 0)}px`,
					top: `${rotation.yPx - fromTop}px`,
					right: 'auto',
					width: `${rotation.lengthPx}px`,
					transformOrigin: '0 0',
					transform: `rotate(${rotation.degrees}deg)`,
				});
			}
			const textFrame = geometry.textFrame;
			if (textFrame) {
				cell.style.overflow = 'visible';
				rowEl.style.zIndex = '1';
				Object.assign(content.style, {
					left: `${spaced ? -left : 0}px`,
					top: `${-fromTop}px`,
					right: 'auto',
					bottom: 'auto',
					width: `${textFrame.heightPx}px`,
					height: `${textFrame.widthPx}px`,
					overflow: 'hidden',
					transformOrigin: '0 0',
					transform: `matrix(${cellTextFrameTransform(textFrame).join(',')})`,
				});
			}
			const nestedTables = row.cellTables?.[cellIndex] ?? [];
			if (nestedTables.length) {
				const layer = document.createElement('div');
				layer.className = 'dve-print-cell-frame-layer';
				layer.setAttribute('aria-hidden', 'true');
				Object.assign(layer.style, {
					position: 'absolute',
					left: `${geometry.xPx}px`,
					top: '0px',
					width: `${geometry.widthPx}px`,
					height: `${Math.max(row.heightPx, cellTop + (spaced?.mergedHeightPx ?? cellHeight))}px`,
					overflowX: 'visible',
					overflowY: 'clip',
					pointerEvents: 'none',
					zIndex: '1',
				});

				// The layout includes the top border in the nested table's origin.
				if (!geometry.borderInsetsReserved) {
					layer.style.boxSizing = 'border-box';
					layer.style.borderLeft = cssBorder(borders?.left);
					layer.style.borderLeftColor = 'transparent';
				}
				const origin = document.createElement('div');
				origin.className = 'dve-print-cell-frame-origin';
				Object.assign(origin.style, {
					position: 'absolute',
					left: `${geometry.paddingLeftPx}px`,
					top: `${offset}px`,
				});
				for (const nested of nestedTables) {
					const frame = renderTable(nested, nested.widthPx ?? geometry.widthPx, () => null);
					frame.classList.add('dve-print-nested-table');
					frame.setAttribute('aria-hidden', 'true');
					frame.style.pointerEvents = 'none';
					origin.append(frame);
				}
				layer.append(origin);
				frameLayers.push(layer);
			}
			for (const paragraph of paragraphs) {
				const element = renderParagraph(paragraph, textFrame ? 0 : contentX);
				if (element) content.append(element);
			}
			cell.append(content);
			rowEl.append(cell);
		});
		rowEl.append(...rules, ...frameLayers);
		table.append(rowEl);
	});
	return table;
}
