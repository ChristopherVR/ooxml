import type JSZip from 'jszip';
import { encodeBase64 } from '../../digest/base64';
import { EMU_PER_PIXEL } from '../../units/constants';
import { cellKey, formatAddress } from '../address';
import { IMAGE_EXTENSIONS } from '../media-part';
import { anchorToPixelBox } from '../layout/anchors';
import { createGridMetrics, type GridMetrics } from '../layout/metrics';
import type { ImageObject, Workbook, Worksheet } from '../model';
import { cellPictureInfo } from '../rich-values';
import { sheetRef } from './formula-write';
import { esc } from './odf';
import { pictureLookXml } from './write-picture-look';
import { emuPoints as points, normalTurn, placeXml } from './transform';
import { ChartWriter } from './write-chart';
import { ShapeWriter, isWritableShape, shapeBox } from './write-shapes';

type SavedImage = {
	path: string;
	info: NonNullable<ReturnType<typeof cellPictureInfo>>;
	bytes: Uint8Array;
};

/** Whether the picture is repeated or does not fill its frame. */
const isPlaced = ({ tile, fillRect }: NonNullable<ImageObject['layout']>): boolean =>
	!!tile || (!!fillRect && Object.values(fillRect).some(Boolean));

/** Collect each picture once, even when several sheets reference the same media part. */
export class PictureWriter {
	private readonly charts: ChartWriter;
	private readonly shapes = new ShapeWriter();
	private embeddedBytes = 0;
	private readonly images = new Map<string, SavedImage>();

	constructor(private readonly flatLimit?: number) {
		this.charts = new ChartWriter(flatLimit !== undefined);
	}

	/** The picture and the graphic properties of its frame. */
	private image(
		book: Workbook,
		image: ImageObject,
		loss: Set<string>,
	): { body: string; look: string } | undefined {
		let item = this.images.get(image.partName);
		if (!item) {
			const bytes = book.source?.parts.get(image.partName);
			const info = bytes && cellPictureInfo(bytes);
			const extension = info && IMAGE_EXTENSIONS[info.mimeType];
			if (!bytes || !info || !extension) {
				loss.add('Some pictures are missing or in a format that cannot be saved in .ods.');
				return undefined;
			}
			const path = `Pictures/image${this.images.size + 1}.${extension}`;
			item = { path, info, bytes };
			this.images.set(image.partName, item);
		}
		const look = pictureLookXml(image, item.info, item.bytes);
		if (
			look === undefined ||
			image.svgPartName ||
			image.effects?.length ||
			image.shadow ||
			image.line ||
			image.frameFormat ||
			image.frameEffects?.length ||
			image.effectDag ||
			(image.layout && isPlaced(image.layout)) ||
			image.scene3d ||
			image.shape3d ||
			image.style ||
			(image.geometry && image.geometry !== 'rect')
		)
			loss.add(
				'Some pictures are saved in .ods without their borders, effects and colour adjustments.',
			);
		if (this.flatLimit !== undefined) {
			// Flat XML repeats every reference, even when the package shares one image.
			this.embeddedBytes += 4 * Math.ceil(item.bytes.length / 3);
			if (this.embeddedBytes > this.flatLimit)
				throw new Error('The inline pictures exceed the flat spreadsheet size limit.');
			return {
				look: look ?? '',
				body: `<draw:image><office:binary-data>${encodeBase64(item.bytes)}</office:binary-data></draw:image>`,
			};
		}
		return {
			look: look ?? '',
			body: `<draw:image xlink:href="${item.path}" xlink:type="simple" xlink:show="embed" xlink:actuate="onLoad"/>`,
		};
	}

	forSheet(book: Workbook, sheet: Worksheet, loss: Set<string>): Map<number, string> {
		const frames = new Map<number, string>();
		let metrics: GridMetrics | undefined;
		for (const drawing of sheet.drawings) {
			const shape = isWritableShape(drawing) ? drawing : undefined;
			if (!shape && drawing.kind !== 'image' && drawing.kind !== 'chart') continue;
			const { from, to } = drawing.anchor;
			metrics ??= createGridMetrics(sheet, { zoom: 100 });
			const box = anchorToPixelBox(sheet, drawing.anchor, metrics);
			const fixed = drawing.kind === 'image' && (drawing.resized ?? drawing.fixedExtent);
			const end =
				to && !fixed
					? ` table:end-cell-address="${esc(sheetRef(sheet.name) + formatAddress(to))}" table:end-x="${points(to.colOffset)}" table:end-y="${points(to.rowOffset)}"`
					: '';
			const key = cellKey(from.row, from.col);
			if (shape) {
				if (shape.shape.hidden) loss.add('Hidden shapes may become visible in .ods.');
				const place = shapeBox(shape.shape, {
					x: from.colOffset,
					y: from.rowOffset,
					w: Math.max(0, box.w) * EMU_PER_PIXEL,
					h: Math.max(0, box.h) * EMU_PER_PIXEL,
				});
				frames.set(
					key,
					(frames.get(key) ?? '') + this.shapes.xml(shape, place, end, book.theme, loss),
				);
				continue;
			}
			if (drawing.kind !== 'image' && drawing.kind !== 'chart') continue;
			const w = fixed ? fixed.cx : Math.max(1, box.w) * EMU_PER_PIXEL;
			const h = fixed ? fixed.cy : Math.max(1, box.h) * EMU_PER_PIXEL;
			const image = drawing.kind === 'image' ? this.image(book, drawing, loss) : undefined;
			const body =
				drawing.kind === 'image'
					? image?.body
					: this.charts.object(book, sheet, drawing, points(w), points(h), loss);
			if (!body) continue;
			// The end cell is that of the box as drawn, which a turn moves: it is left out.
			const turn = drawing.kind === 'image' ? normalTurn(drawing.rotation ?? 0) : 0;
			const style = image?.look ? ` draw:style-name="${this.shapes.graphic(image.look)}"` : '';
			const place = placeXml({ x: from.colOffset, y: from.rowOffset, w, h }, turn);
			const name = drawing.name ? ` draw:name="${esc(drawing.name)}"` : '';
			const desc = drawing.description ? `<svg:desc>${esc(drawing.description)}</svg:desc>` : '';
			if (drawing.hidden) loss.add('Hidden pictures and charts may become visible in .ods.');
			const frame = `<draw:frame${name}${style}${turn ? '' : end}${place}>${body}${desc}</draw:frame>`;
			frames.set(key, (frames.get(key) ?? '') + frame);
		}
		return frames;
	}

	/** What the shapes keep with the named styles, once every sheet is written. */
	get named(): string {
		return this.shapes.named;
	}

	/** Automatic styles of the shapes, once every sheet is written. */
	get styles(): string {
		return this.shapes.automatic;
	}

	write(zip: JSZip, date: Date): string {
		let entries = this.charts.write(zip, date);
		for (const { path, info, bytes } of this.images.values()) {
			zip.file(path, bytes, { date, createFolders: false });
			entries += `<manifest:file-entry manifest:full-path="${path}" manifest:media-type="${esc(info.mimeType)}"/>`;
		}
		return entries;
	}
}
