import type JSZip from 'jszip';
import { chartPointBudget } from '../../chart/point-limit';
import { decodeXmlBytes } from '../../xml/index';
import { decodeBase64 } from '../../digest/base64';
import { RASTER_IMAGE_LIMITS } from '../../drawingml/raster-image';
import { declaredEntrySize } from '../../opc/zip-limits';
import { EMU_PER_PIXEL, EMU_PER_POINT } from '../../units/constants';
import type { CellAddress } from '../address';
import { IMAGE_EXTENSIONS } from '../media-part';
import { anchorToPixelBox } from '../layout/anchors';
import { createGridMetrics, type GridMetrics } from '../layout/metrics';
import { turnedBoxToAnchor } from '../layout/turned-box';
import type {
	ChartObject,
	DrawingAnchor,
	ImageObject,
	UnsupportedDrawingObject,
	Workbook,
	Worksheet,
} from '../model';
import { isWorkbookTooLargeError, parseReadOnlyDataXml } from '../read/limits';
import { readChart } from './read-chart';
import { cellPictureInfo } from '../rich-values';
import { NS, attr, child, is, kids, lengthToPoints } from './odf';
import { readPictureLook } from './picture-look';
import { readTableRange } from './ranges';
import { type OdsShape, readShape } from './shapes';
import type { OdsStyleBook } from './styles-read';
import { readTransform, transformBox, type OdsBox } from './transform';

const maxBytes = RASTER_IMAGE_LIMITS.maxImageBytes;
const APPROXIMATE = 'Some drawing effects or transforms may differ.';
const missing = 'Some drawings, charts or pictures could not be imported.';
interface Frame {
	sheet: Worksheet;
	frame: Element;
	image?: Element;
	object?: Element;
	shape?: OdsShape;
	at?: CellAddress;
	path?: string;
}

/** Collect references without expanding repeated rows or following links outside the package. */
export class PictureReader {
	private readonly points = chartPointBudget();
	readonly charts = new Set<string>();
	private readonly frames: Frame[] = [];
	private readonly media = new Map<Uint8Array, string>();
	private readonly metrics = new Map<Worksheet, GridMetrics>();
	constructor(
		private readonly warn: (message: string) => void,
		private readonly styles: OdsStyleBook,
	) {}

	collect(parent: Element, sheet: Worksheet, at?: CellAddress, repeated = false) {
		for (const frame of kids(parent)) {
			if (frame.namespaceURI !== NS.draw) continue;
			const image = child(frame, NS.draw, 'image');
			const object = child(frame, NS.draw, 'object');
			const shape = image || object ? undefined : readShape(frame, this.styles, this.warn);
			if (!shape && (!is(frame, NS.draw, 'frame') || (!image && !object))) {
				this.warn(missing);
				continue;
			}
			if (repeated) this.warn('Only the first drawing in a repeated cell was imported.');
			const item: Frame = { sheet, frame };
			if (image) item.image = image;
			if (object) item.object = object;
			if (shape) item.shape = shape;
			if (at) item.at = at;
			const path = attr(image, NS.xlink, 'href')?.replace(/^\.\//, '');
			// Desktop Excel stores its embedded ODS images under media/.
			if (path && /^(?:Pictures|ObjectReplacements|media)\/[^/\\?#]+$/.test(path)) item.path = path;
			this.frames.push(item);
		}
	}

	async fromZip(workbook: Workbook, zip: JSZip, maxNodes: number) {
		const loaded = new Map<string, Uint8Array>();
		const visited = new Set<string>();
		for (const item of this.frames) {
			const folder = attr(item.object, NS.xlink, 'href')
				?.replace(/^\.\//, '')
				.replace(/\/$/, '')
				.replace(/%20/gi, ' ');
			if (folder && /^[^./\\:?#][^/\\:?#]*$/.test(folder) && !visited.has(folder)) {
				visited.add(folder);
				const entry = zip.file(`${folder}/content.xml`);
				if (entry) {
					try {
						const xml = decodeXmlBytes(await entry.async('uint8array'));
						const root = parseReadOnlyDataXml(xml, 'OpenDocument chart', maxNodes).documentElement;
						if (is(root, NS.office, 'document-content') && this.chart(workbook, item, root)) {
							this.charts.add(folder);
							continue;
						}
					} catch (error) {
						if (isWorkbookTooLargeError(error)) throw error;
						this.warn(missing);
					}
				}
			}
			const path = item.path;
			if (path && !loaded.has(path)) {
				const entry = zip.file(path);
				if (entry && declaredEntrySize(entry) <= maxBytes)
					loaded.set(path, await entry.async('uint8array'));
			}
			this.place(workbook, item, path ? loaded.get(path) : undefined);
		}
	}

	fromFlat(workbook: Workbook) {
		for (const item of this.frames) this.place(workbook, item);
	}

	private chart(workbook: Workbook, item: Frame, root: Element): boolean {
		const chart = readChart(root, workbook, this.points, this.warn);
		if (!chart) return false;
		this.anchor(item, chart, 480, 288);
		return true;
	}

	private place(workbook: Workbook, item: Frame, bytes?: Uint8Array) {
		const { image, object, shape } = item;
		if (shape)
			return this.anchor(
				item,
				{
					kind: 'unsupported',
					description: shape.node.textBox ? 'text box' : 'shape',
					shape: shape.node,
				},
				0,
				0,
			);
		if (object) {
			const inline = child(object, NS.office, 'document');
			if (inline && this.chart(workbook, item, inline)) return;
			this.warn('An embedded object could not be converted. Only its available preview is shown.');
		}
		if (!image) return;
		if (!bytes) {
			const data = child(image, NS.office, 'binary-data')?.textContent;
			if (data && data.length <= maxBytes * 2) bytes = decodeBase64(data);
		}
		const info = bytes && cellPictureInfo(bytes);
		if (!info || !bytes) return this.warn(missing);
		let partName = this.media.get(bytes);
		if (!partName) {
			partName = `xl/media/image${this.media.size + 1}.${IMAGE_EXTENSIONS[info.mimeType]}`;
			this.media.set(bytes, partName);
			workbook.source ??= { parts: new Map() };
			workbook.source.parts.set(partName, bytes);
		}
		this.anchor(
			item,
			{
				kind: 'image',
				contentType: info.mimeType,
				partName,
				...readPictureLook(
					this.styles.graphic(attr(item.frame, NS.draw, 'style-name')),
					info,
					bytes,
					() => this.warn(APPROXIMATE),
				),
			},
			info.pixelWidth,
			info.pixelHeight,
		);
	}

	/** A box in pixels after a `draw:transform`, or undefined when a picture cannot follow it. */
	private turn(raw: string, { x, y, w, h }: OdsBox) {
		const transform = readTransform(raw);
		const scale = EMU_PER_PIXEL / EMU_PER_POINT;
		const placed =
			transform &&
			transformBox(transform, { x: x * scale, y: y * scale, w: w * scale, h: h * scale });
		if (!placed) return undefined;
		const { box } = placed;
		return {
			...placed,
			box: { x: box.x / scale, y: box.y / scale, w: box.w / scale, h: box.h / scale },
		};
	}

	private anchor(
		{ frame, at, sheet, shape }: Frame,
		content:
			| Omit<ChartObject, 'anchor'>
			| Omit<ImageObject, 'anchor'>
			| Omit<UnsupportedDrawingObject, 'anchor'>,
		width: number,
		height: number,
	) {
		const length = (ns: string, key: string, fallback = 0) => {
			const pt = lengthToPoints(attr(frame, ns, key));
			return pt !== undefined && Math.abs(pt) < 1e7
				? (pt * EMU_PER_POINT) / EMU_PER_PIXEL
				: fallback;
		};
		const pixels = (pt: number) => (pt * EMU_PER_POINT) / EMU_PER_PIXEL;
		// A straight line may have no width or height.
		let box = shape
			? {
					x: pixels(shape.box.x),
					y: pixels(shape.box.y),
					w: pixels(shape.box.w),
					h: pixels(shape.box.h),
				}
			: {
					x: length(NS.svg, 'x'),
					y: length(NS.svg, 'y'),
					w: Math.max(1, length(NS.svg, 'width', width)),
					h: Math.max(1, length(NS.svg, 'height', height)),
				};
		const raw = shape ? undefined : attr(frame, NS.draw, 'transform');
		const placed = raw && content.kind === 'image' ? this.turn(raw, box) : undefined;
		if (placed && content.kind === 'image') {
			box = placed.box;
			if (placed.rotation) content.rotation = placed.rotation;
			if (placed.flipV) {
				if (content.flipV) delete content.flipV;
				else content.flipV = true;
			}
		}
		const { x, y, w, h } = box;
		let anchor: DrawingAnchor;
		const grid = () => {
			let found = this.metrics.get(sheet);
			if (!found) this.metrics.set(sheet, (found = createGridMetrics(sheet, { zoom: 100 })));
			return found;
		};
		if (at && (shape?.turned || placed)) {
			// The box of a turned drawing can start before the cell that holds it.
			const cell = { ...at, colOffset: 0, rowOffset: 0 };
			const origin = anchorToPixelBox(sheet, { from: cell }, grid());
			const on = { x: origin.x + x, y: origin.y + y, w, h };
			anchor = turnedBoxToAnchor(sheet, on, shape?.node.rotation, grid());
		} else if (at) {
			const from = {
				...at,
				colOffset: Math.round(x * EMU_PER_PIXEL),
				rowOffset: Math.round(y * EMU_PER_PIXEL),
			};
			const end = readTableRange(attr(frame, NS.table, 'end-cell-address') ?? '');
			anchor =
				end?.sheet === sheet.name
					? {
							from,
							to: {
								...end.range.end,
								colOffset: Math.round(length(NS.table, 'end-x') * EMU_PER_PIXEL),
								rowOffset: Math.round(length(NS.table, 'end-y') * EMU_PER_PIXEL),
							},
						}
					: { from, ext: { cx: Math.round(w * EMU_PER_PIXEL), cy: Math.round(h * EMU_PER_PIXEL) } };
		} else {
			anchor = turnedBoxToAnchor(sheet, { x, y, w, h }, shape?.node.rotation, grid());
		}
		const drawing = { ...content, anchor };
		if (drawing.kind === 'unsupported') {
			sheet.drawings.push(drawing);
			return;
		}
		const name = attr(frame, NS.draw, 'name');
		const description = child(frame, NS.svg, 'desc')?.textContent;
		if (name) drawing.name = name;
		if (description) drawing.description = description;
		// The style of a picture has been read (`readPictureLook`).
		if ((raw && !placed) || (drawing.kind === 'chart' && attr(frame, NS.draw, 'style-name')))
			this.warn(APPROXIMATE);
		sheet.drawings.push(drawing);
	}
}
