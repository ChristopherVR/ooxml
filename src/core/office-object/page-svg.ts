import {
	cellTextFrameTransform,
	cellVerticalOffset,
	paragraphFrameBounds,
	spacedFrameFill,
	spacedCellFill,
	type LayoutBlockBox,
	type LayoutFloatBox,
	type LayoutObject,
	type LayoutParagraphBox,
	type LayoutTableBox,
	type TextBoxLayout,
	type TextMeasurer,
} from '../docx/layout/index';
import { borderSvg, fragmentSvg } from './page-text-svg';
import { escapeSvg, imageSvg, nestedSvg, px } from './svg';

/** Tables and text boxes in each other deeper than this are left out of the picture. */
const MAX_DEPTH = 8;
const DOCX_PART = /href="docx-part:([^"]*)"/g;

type Placed = LayoutObject | LayoutFloatBox;

/** Draws laid-out blocks of a document as SVG. */
export class PageSvg {
	#clips = 0;
	#depth = 0;
	constructor(
		private readonly measurer: TextMeasurer,
		private readonly pictureUrl: (partName: string) => string | undefined,
	) {}

	block(box: LayoutBlockBox, x: number, y: number): string {
		if (this.#depth >= MAX_DEPTH) return '';
		this.#depth++;
		try {
			return box.kind === 'paragraph' ? this.#paragraph(box, x, y) : this.#table(box, x, y);
		} finally {
			this.#depth--;
		}
	}

	#fill(color: string | undefined, x: number, y: number, w: number, h: number): string {
		return color && w > 0 && h > 0
			? `<rect x="${px(x)}" y="${px(y)}" width="${px(w)}" height="${px(h)}" fill="${escapeSvg(color)}"/>`
			: '';
	}

	#clipped(content: string, x: number, y: number, w: number, h: number): string {
		if (!content) return '';
		const id = `clip${++this.#clips}`;
		return (
			`<clipPath id="${id}"><rect x="${px(x)}" y="${px(y)}" width="${px(w)}" height="${px(h)}"/></clipPath>` +
			`<g clip-path="url(#${id})">${content}</g>`
		);
	}

	#paragraph(box: LayoutParagraphBox, originX: number, originY: number): string {
		const x = originX + (box.xPx ?? 0);
		const y = originY + box.yPx;
		if (box.turnedText) {
			const { rotation, boxes } = box.turnedText;
			const text = boxes.map((inner) => this.block(inner, 0, 0)).join('');
			return `<g transform="translate(${px(x + rotation.xPx)} ${px(y + rotation.yPx)}) rotate(${rotation.degrees})">${text}</g>`;
		}
		const parts: string[] = [];
		if (box.frame) {
			const { frame } = box;
			const { topPx, heightPx } = paragraphFrameBounds(frame, box.heightPx);
			const left = x + frame.leftPx;
			const top = y + topPx;
			parts.push(this.#fill(frame.shading, left, top, frame.widthPx, heightPx));
			const { borders } = frame;
			if (borders)
				parts.push(
					borderSvg(borders.top, left, top, frame.widthPx, true),
					borderSvg(borders.left, left, top, heightPx, false),
					borderSvg(
						borders.bottom,
						left,
						top + heightPx - (borders.bottom?.widthPx ?? 0),
						frame.widthPx,
						true,
					),
					borderSvg(
						borders.right,
						left + frame.widthPx - (borders.right?.widthPx ?? 0),
						top,
						heightPx,
						false,
					),
				);
		}
		for (const line of box.lines) {
			const lineY = y + line.yPx;
			for (const fragment of line.fragments)
				if (fragment.background && !fragment.object)
					parts.push(
						this.#fill(
							fragment.background,
							x + fragment.xPx,
							lineY + (fragment.topPx ?? 0),
							fragment.widthPx,
							fragment.boxHeightPx ?? line.heightPx,
						),
					);
			for (const fragment of line.fragments) {
				if (!fragment.object) {
					parts.push(fragmentSvg(fragment, line, x, lineY, this.measurer));
					continue;
				}
				const { object } = fragment;
				parts.push(
					object.noteSeparator
						? this.#fill('#000000', x + fragment.xPx, lineY, object.widthPx, 1)
						: this.object(object, x + fragment.xPx, lineY + (fragment.topPx ?? 0)),
				);
			}
		}
		return parts.join('');
	}

	/** A picture, chart or shape with its text, in its box. */
	object(object: Placed, x: number, y: number): string {
		const { widthPx: w, heightPx: h } = object;
		const box = { x, y, w, h };
		const parts: string[] = [];
		if ('rule' in object && object.rule)
			return this.#fill(object.rule.color, x, y + h / 2, w, object.rule.heightPx);
		if (object.chart?.svg)
			parts.push(
				nestedSvg(
					object.chart.svg.replace(DOCX_PART, (_, part: string) => {
						const url = this.pictureUrl(part);
						return url ? `href="${url}"` : '';
					}),
					box,
				),
			);
		else if (object.partName) {
			const crop = object.pictureFill?.crop;
			parts.push(
				imageSvg(this.pictureUrl(object.partName), box, {
					left: crop?.cropLeft ?? 0,
					top: crop?.cropTop ?? 0,
					right: crop?.cropRight ?? 0,
					bottom: crop?.cropBottom ?? 0,
				}),
			);
		}
		const inline = 'inlineText' in object ? object.inlineText : undefined;
		if (inline) parts.push(this.#textBox(inline, x, y));
		if (object.textBoxLayout) {
			const turn = object.chart?.rotation;
			const text = this.#textBox(object.textBoxLayout, x, y);
			parts.push(
				turn
					? `<g transform="rotate(${px(turn)} ${px(x + w / 2)} ${px(y + h / 2)})">${text}</g>`
					: text,
			);
		}
		for (const child of object.groupTextBoxes ?? [])
			parts.push(this.#textBox(child.layout, x + child.xPx, y + child.yPx));
		return parts.join('');
	}

	#textBox({ frame, rotation, blocks }: TextBoxLayout, x: number, y: number): string {
		const left = x + frame.xPx;
		const top = y + frame.yPx;
		const text = rotation
			? `<g transform="matrix(${cellTextFrameTransform({ ...frame, xPx: left, yPx: top, rotation })
					.map(px)
					.join(' ')})">` + `${blocks.map((block) => this.block(block, 0, 0)).join('')}</g>`
			: blocks.map((block) => this.block(block, left, top)).join('');
		return this.#clipped(text, left, top, frame.widthPx, frame.heightPx);
	}

	#table(box: LayoutTableBox, originX: number, originY: number): string {
		const x = originX + (box.xPx ?? 0);
		const y = originY + box.yPx;
		const fills: string[] = [];
		const borders: string[] = [];
		const texts: string[] = [];
		box.rows.forEach((row, rowIndex) => {
			const rowY = y + row.yPx;
			const lastRow = rowIndex === box.rows.length - 1;
			for (const fill of spacedFrameFill(row))
				fills.push(
					this.#fill(fill.color, x + fill.xPx, rowY + fill.yPx, fill.widthPx, fill.heightPx),
				);
			row.cells.forEach((paragraphs, cellIndex) => {
				const cell = row.geometry?.[cellIndex];
				if (!cell) return;
				const cellX = x + cell.xPx;
				const width = cell.widthPx;
				const top = rowY + (cell.box?.topPx ?? 0);
				const height = cell.box?.heightPx ?? row.heightPx;
				if (cell.box)
					for (const fill of spacedCellFill(cell))
						fills.push(
							this.#fill(fill.color, x + fill.xPx, rowY + fill.yPx, fill.widthPx, fill.heightPx),
						);
				else fills.push(this.#fill(cell.shading, cellX, rowY, width, row.heightPx));
				const edges = cell.borders;
				const own = !!cell.box;
				const lastCell = cellIndex === row.cells.length - 1;
				borders.push(
					borderSvg(edges?.top, cellX, top, width, true),
					borderSvg(
						edges?.left,
						cellX - (own ? 0 : (edges?.left?.widthPx ?? 0) / 2),
						top,
						height,
						false,
					),
				);
				if (lastCell || own)
					borders.push(
						borderSvg(
							edges?.right,
							cellX + width - (edges?.right?.widthPx ?? 0) / (own ? 1 : 2),
							top,
							height,
							false,
						),
					);
				if (lastRow || own)
					borders.push(
						borderSvg(
							edges?.bottom,
							cellX,
							top + height - (edges?.bottom?.widthPx ?? 0),
							width,
							true,
						),
					);
				const contentX =
					cellX +
					(cell.borderInsetsReserved ? 0 : (edges?.left?.widthPx ?? 0)) +
					cell.paddingLeftPx;
				const contentY = rowY + cellVerticalOffset(cell, row.heightPx);
				for (const nested of row.cellTables?.[cellIndex] ?? [])
					texts.push(this.block(nested, cellX + cell.paddingLeftPx, contentY));
				const inside = (left: number, down: number) =>
					paragraphs.map((paragraph) => this.block(paragraph, left, down)).join('');
				const turned = cell.textFrame ? undefined : cell.textRotation;
				if (turned)
					texts.push(
						`<g transform="translate(${px(cellX + turned.xPx)} ${px(rowY + turned.yPx)}) rotate(${turned.degrees})">${inside(0, 0)}</g>`,
					);
				else if (cell.textFrame)
					texts.push(
						`<g transform="translate(${px(cellX)} ${px(rowY)}) matrix(${cellTextFrameTransform(cell.textFrame).map(px).join(' ')})">${inside(0, 0)}</g>`,
					);
				else if ((cell.mergeRows ?? 1) > 1) texts.push(inside(contentX, contentY));
				else texts.push(this.#clipped(inside(contentX, contentY), cellX, top, width, height));
			});
		});
		return fills.join('') + texts.join('') + borders.join('');
	}
}
