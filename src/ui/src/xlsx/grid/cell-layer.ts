// DOM painter for one quadrant's cells. Nodes are keyed by cell and recycled through a pool, and
// a node is only rewritten when its paint signature changed, so scrolling touches the rows and
// columns that came into view and an edit touches the cells whose view changed.
import type { CellView } from 'ooxml-core/xlsx';
import { pictureUrl } from 'ooxml-core/opc';
import { createIconSvg } from '../../icons';
import {
	alignItems,
	cssFont,
	diagonalSvg,
	edgeCss,
	fillPaint,
	hasBorders,
	justify,
	SHEET_ICONS,
	textAlign,
	textDecoration,
} from 'ooxml-core/xlsx/ui';
import type { CellItem } from 'ooxml-core/xlsx/ui';
import { h, svgNode } from './dom';
import { iconSvg } from 'ooxml-core/xlsx/ui';
import { sparklineSvg } from './sparkline';

interface CellNode extends HTMLDivElement {
	xgItem?: CellItem | undefined;
	xgZoom?: number;
}

const LINKED_DATA_PATHS = {
	stocks: SHEET_ICONS.chartLine,
	geography: SHEET_ICONS.linkedGeography,
	generic: SHEET_ICONS.evaluateFormula,
};

const viewKeys = new WeakMap<CellView, string>();
const contentKeys = new WeakMap<object, number>();
const pictureUrls = new WeakMap<HTMLElement, { bytes: Uint8Array; url: string }>();
let nextContent = 0;

function contentKey(content: object): number {
	let id = contentKeys.get(content);
	if (id === undefined) {
		id = nextContent++;
		contentKeys.set(content, id);
	}
	return id;
}

function releasePicture(node: HTMLElement): void {
	const entry = pictureUrls.get(node);
	if (!entry) return;
	node.ownerDocument.defaultView?.URL.revokeObjectURL(entry.url);
	pictureUrls.delete(node);
}

const viewKey = (view: CellView): string => {
	let key = viewKeys.get(view);
	if (key === undefined) {
		if (view.picture || view.linkedData) {
			const { picture, linkedData, ...plain } = view;
			if (picture) {
				const { bytes, ...layout } = picture;
				key = JSON.stringify([plain, contentKey(bytes), layout]);
			} else if (linkedData) key = JSON.stringify([plain, contentKey(linkedData)]);
			else key = JSON.stringify(view);
		} else key = JSON.stringify(view);
		viewKeys.set(view, key);
	}
	return key;
};

function samePaint(a: CellItem | undefined, b: CellItem): boolean {
	return (
		a !== undefined &&
		a.x === b.x &&
		a.y === b.y &&
		a.w === b.w &&
		a.h === b.h &&
		a.textLeft === b.textLeft &&
		a.textWidth === b.textWidth &&
		a.fontScale === b.fontScale &&
		a.errorMark === b.errorMark &&
		a.overflowing === b.overflowing &&
		a.merged === b.merged &&
		a.text === b.text &&
		(a.view === b.view || viewKey(a.view) === viewKey(b.view))
	);
}

export class CellLayer {
	readonly element: HTMLDivElement;
	readonly #doc: Document;
	readonly #nodes = new Map<string, CellNode>();
	readonly #pool: CellNode[] = [];

	constructor(doc: Document) {
		this.#doc = doc;
		this.element = h(doc, 'div', 'xg-cells');
	}

	get size(): number {
		return this.#nodes.size;
	}

	/** Paints `items`; nodes not in the list go back to the pool. */
	render(items: readonly CellItem[], zoom: number): void {
		const keep = new Set<string>();
		for (const item of items) {
			keep.add(item.key);
			let node = this.#nodes.get(item.key);
			if (!node) {
				node = this.#pool.pop() ?? (h(this.#doc, 'div', 'xg-c') as CellNode);
				this.#nodes.set(item.key, node);
				if (node.parentNode !== this.element) this.element.append(node);
				node.hidden = false;
			}
			if (node.xgZoom !== zoom || !samePaint(node.xgItem, item))
				paintCell(this.#doc, node, item, zoom);
			node.xgItem = item;
			node.xgZoom = zoom;
		}
		for (const [key, node] of this.#nodes) {
			if (keep.has(key)) continue;
			this.#nodes.delete(key);
			releasePicture(node);
			node.hidden = true;
			node.xgItem = undefined;
			if (this.#pool.length < 400) this.#pool.push(node);
			else node.remove();
		}
	}

	nodeAt(row: number, col: number): HTMLElement | undefined {
		return this.#nodes.get(`${row}:${col}`);
	}

	clear(): void {
		this.render([], 100);
	}
}

function paintText(doc: Document, box: HTMLElement, item: CellItem, zoom: number): void {
	const { view } = item;
	const font = view.font;
	const style = box.style;
	style.left = `${item.textLeft}px`;
	style.width = `${item.textWidth}px`;
	style.font = cssFont(font, zoom * item.fontScale);
	style.color = font.color;
	// Rich runs carry their own decoration; a box decoration would underline every run.
	const rich = !!view.rich?.length && item.text === view.text;
	style.textDecoration = rich ? 'none' : textDecoration(font);
	style.justifyContent = justify(view.hAlign);
	style.alignItems = alignItems(view.vAlign);
	style.textAlign = textAlign(view.hAlign);
	style.whiteSpace = view.wrap ? 'pre-wrap' : 'pre';
	const pad = Math.max(1, Math.round(2 * (zoom / 100)));
	const indent = pad + view.indentPx * (zoom / 100);
	style.paddingLeft = `${view.hAlign === 'left' || view.hAlign === 'distributed' ? indent : pad}px`;
	style.paddingRight = `${view.hAlign === 'right' ? indent : pad}px`;
	box.classList.toggle('xg-wrap', view.wrap);
	box.classList.toggle('xg-vert', Boolean(view.verticalText));
	box.classList.toggle('xg-over', item.overflowing);
	const span = h(doc, 'span', 'xg-tx');
	if (view.rotation) span.style.transform = `rotate(${-view.rotation}deg)`;
	if (font.vertAlign) span.style.verticalAlign = font.vertAlign === 'super' ? 'super' : 'sub';
	if (rich) {
		for (const run of view.rich!) {
			const part = h(doc, 'span');
			part.textContent = run.text;
			part.style.font = cssFont(run.font, zoom * item.fontScale);
			part.style.color = run.font.color;
			part.style.textDecoration = textDecoration(run.font);
			if (run.font.vertAlign)
				part.style.verticalAlign = run.font.vertAlign === 'super' ? 'super' : 'sub';
			span.append(part);
		}
	} else span.textContent = item.text;
	box.replaceChildren(span);
}

function paintBorders(doc: Document, node: HTMLElement, item: CellItem): void {
	const b = item.view.borders;
	if (!hasBorders(b)) return;
	const box = h(doc, 'div', 'xg-b');
	box.style.width = `${item.w + 1}px`;
	box.style.height = `${item.h + 1}px`;
	if (b.top) box.style.borderTop = edgeCss(b.top);
	if (b.right) box.style.borderRight = edgeCss(b.right);
	if (b.bottom) box.style.borderBottom = edgeCss(b.bottom);
	if (b.left) box.style.borderLeft = edgeCss(b.left);
	node.append(box);
	const diagonal = diagonalSvg(b, item.w, item.h);
	if (diagonal) {
		const svg = svgNode(doc, diagonal);
		svg.setAttribute('class', 'xg-diag');
		node.append(svg);
	}
}

/** Writes a cell node from scratch (only called when its signature changed). */
export function paintCell(doc: Document, node: HTMLElement, item: CellItem, zoom: number): void {
	const { view } = item;
	const style = node.style;
	style.left = `${item.x}px`;
	style.top = `${item.y}px`;
	style.width = `${item.w}px`;
	style.height = `${item.h}px`;
	const fill = fillPaint(view.fill);
	style.backgroundColor =
		fill?.background ?? (item.merged ? 'var(--xve-sheet-bg, var(--office-paper, #fff))' : '');
	style.backgroundImage = fill?.image ?? '';
	node.className = `xg-c${item.overflowing ? ' xg-c-over' : ''}${view.hasHyperlink ? ' xg-link' : ''}${item.merged ? ' xg-merged' : ''}`;
	const picture = view.picture;
	const previousPicture = pictureUrls.get(node);
	if (previousPicture?.bytes !== picture?.bytes) releasePicture(node);
	node.replaceChildren();
	const urlApi = doc.defaultView?.URL;
	if (picture && urlApi?.createObjectURL) {
		const url =
			previousPicture?.bytes === picture.bytes
				? previousPicture.url
				: pictureUrl(picture.bytes, picture.mimeType, (blob) => urlApi.createObjectURL(blob));
		if (url) {
			pictureUrls.set(node, { bytes: picture.bytes, url });
			const image = doc.createElement('img');
			image.alt = picture.altText;
			image.src = url;
			image.decoding = 'async';
			image.draggable = false;
			image.style.cssText =
				'position:absolute;inset:0;pointer-events:none;width:100%;height:100%;object-fit:contain';
			if (picture.sizing === 1) image.style.objectFit = 'fill';
			if (picture.sizing >= 2) {
				const scale = zoom / 100;
				const ratio = picture.pixelWidth / picture.pixelHeight;
				const width =
					picture.width ?? (picture.height ? picture.height * ratio : picture.pixelWidth);
				const height =
					picture.height ?? (picture.width ? picture.width / ratio : picture.pixelHeight);
				image.style.width = `${width * scale}px`;
				image.style.height = `${height * scale}px`;
			}
			node.append(image);
		}
	}
	// A sparkline is drawn first, behind the cell's bars, icons, text and borders.
	if (view.sparkline) node.append(sparklineSvg(doc, view.sparkline, item.w, item.h, zoom));
	if (view.dataBar) {
		const bar = h(doc, 'div', 'xg-db');
		const width = Math.max(0, Math.min(1, view.dataBar.fraction)) * (item.w - 4);
		bar.style.width = `${width}px`;
		const color = view.dataBar.color;
		const rtl = view.dataBar.direction === 'rightToLeft';
		bar.style.left =
			view.dataBar.start === undefined
				? rtl
					? 'auto'
					: '2px'
				: `${2 + view.dataBar.start * (item.w - 4)}px`;
		bar.style.right = view.dataBar.start === undefined && rtl ? '2px' : 'auto';
		bar.style.background =
			view.dataBar.gradient === false
				? color
				: `linear-gradient(${rtl ? 270 : 90}deg, ${color}, color-mix(in srgb, ${color} 15%, #fff))`;
		bar.style.border = view.dataBar.borderColor ? `1px solid ${view.dataBar.borderColor}` : 'none';
		node.append(bar);
		if (view.dataBar.axis) {
			const axis = h(doc, 'div', 'xg-db-axis');
			axis.style.position = 'absolute';
			axis.style.top = '1px';
			axis.style.bottom = '1px';
			axis.style.left = `${2 + view.dataBar.axis.fraction * (item.w - 4)}px`;
			axis.style.borderLeft = `1px dashed ${view.dataBar.axis.color}`;
			node.append(axis);
		}
	}
	if (view.icon) {
		const icon = svgNode(
			doc,
			iconSvg(view.icon.set, view.icon.index, Math.round(16 * (zoom / 100))),
		);
		icon.setAttribute('class', 'xg-ic');
		node.append(icon);
	}
	const scale = zoom / 100;
	if (view.linkedData) {
		const kind = view.linkedData.kind ?? 'generic';
		const size = String(Math.round(16 * scale));
		const badge = createIconSvg(doc);
		badge.classList.add('xg-data-badge');
		badge.dataset.kind = kind;
		badge.setAttribute('width', size);
		badge.setAttribute('height', size);
		badge.setAttribute('viewBox', '0 0 20 20');
		if (view.icon) badge.style.left = `${2 + 20 * scale}px`;
		const path = doc.createElementNS(badge.namespaceURI, 'path');
		path.setAttribute('d', LINKED_DATA_PATHS[kind] ?? '');
		badge.append(path);
		node.append(badge);
	}
	if (item.text) {
		const box = h(doc, 'div', 'xg-t');
		paintText(doc, box, item, zoom);
		const slots =
			Number(Boolean(view.linkedData)) +
			Number(Boolean(view.icon && (view.linkedData || view.hAlign !== 'right')));
		if (slots) box.style.paddingLeft = `${slots * 20 * scale}px`;
		node.append(box);
	}
	paintBorders(doc, node, item);
	if (view.hasComment) node.append(h(doc, 'div', 'xg-cm'));
	if (item.errorMark) node.append(h(doc, 'div', 'xg-er'));
}
