import { encodeBase64 } from '../../digest/base64';
import { blobUrlToDataUrl } from '../core/core/runtime/blob-url-to-data-url';
import type { PptxElement } from '../core/types/elements';
import type { PptxSlide } from '../core/types/presentation';
import type { PptxTableCell } from '../core/types/table';
import type { TextSegment } from '../core/types/text';
import { parseDataUrlToBytes } from '../core/utils/data-url-utils';

/** Turns a picture address of the model into one a file can carry; `undefined` leaves it out. */
export type PictureInliner = (url: string, quiet?: boolean) => Promise<string | undefined>;

const PICTURE_FIELDS = [
	'imageData',
	'svgData',
	'posterFrameData',
	'previewImageData',
	'posterImage',
] as const;

/** Picture formats a browser does not draw in an SVG `<image>`. */
const UNDRAWABLE = /^data:image\/(?:x-)?(?:emf|wmf|tiff?|vnd\.ms-photo|jxr|wdp)\b/iu;

/**
 * The PNG of a picture a browser does not draw. Without a canvas (the command line, a server) the
 * loader keeps a TIFF as it is, and an address set by a program can hold an EMF or WMF.
 */
async function drawablePicture(url: string): Promise<string | undefined> {
	try {
		const bytes = parseDataUrlToBytes(url)?.bytes;
		if (!bytes) return undefined;
		if (/^data:image\/(?:x-)?[ew]mf\b/iu.test(url)) {
			const { convertMetafilePreview } = await import('../core/utils/metafile-convert');
			return (await convertMetafilePreview(new Uint8Array(bytes).buffer)) ?? undefined;
		}
		const [{ decodeLegacyRaster }, { encodePng }] = await Promise.all([
			import('../../drawingml/legacy-raster'),
			import('../../drawingml/raster-encode'),
		]);
		const raster = await decodeLegacyRaster(bytes);
		if (!raster) return undefined;
		const png = encodePng(raster.width, raster.height, raster.rgb, raster.alpha);
		return `data:image/png;base64,${encodeBase64(png)}`;
	} catch {
		return undefined;
	}
}

/**
 * Keeps the pictures the file carries itself, those a browser cannot draw as PNG. A `blob:` address
 * only resolves in this process, so it is rewritten as data; any other address (a linked picture)
 * is dropped, never written out.
 */
export function deckPictureInliner(onDropped: (reason: string) => void): PictureInliner {
	const seen = new Map<string, Promise<string>>();
	// By content: a picture that several slides show is converted once.
	const converted = new Map<string, Promise<string | undefined>>();
	const inline = async (source: Promise<string> | string, quiet: boolean) => {
		const data = await source;
		const dropped = quiet ? () => {} : onDropped;
		if (!/^data:image\//iu.test(data)) {
			dropped('A picture outside the presentation file was left out.');
			return undefined;
		}
		if (!UNDRAWABLE.test(data)) return data;
		const known = converted.get(data) ?? drawablePicture(data);
		converted.set(data, known);
		const picture = await known;
		if (!picture)
			dropped(
				'A picture in a format browsers do not draw could not be converted and was left out.',
			);
		return picture;
	};
	return (url, quiet = false) => {
		// A data address is its own content: only an address that has to be read is remembered.
		if (!url.startsWith('blob:')) return inline(url, quiet);
		const known = seen.get(url) ?? blobUrlToDataUrl(url, 'image/png');
		seen.set(url, known);
		return inline(known, quiet);
	};
}

const segmentHasPicture = ({ bulletInfo, style }: TextSegment): boolean =>
	!!(bulletInfo?.imageDataUrl || style?.textFillBlipUrl);

const hasPicture = ({ style, textSegments }: PptxTableCell): boolean =>
	!!style?.backgroundImageFillData || !!textSegments?.some(segmentHasPicture);

/** A copy of the slide whose picture addresses all went through `inline`. The deck is unchanged. */
export async function inlineSlidePictures(
	slide: PptxSlide,
	inline: PictureInliner,
): Promise<PptxSlide> {
	const field = async <T extends object>(owner: T, key: keyof T, quiet = false): Promise<T> => {
		const url: unknown = owner[key];
		if (typeof url !== 'string' || !url) return owner;
		const data = await inline(url, quiet);
		return data === url ? owner : { ...owner, [key]: data };
	};
	/** The picture bullets and picture fills of the runs. A fill left out has a warning of its own. */
	const runs = async <T extends { textSegments?: TextSegment[] | undefined }>(
		owner: T,
	): Promise<T> =>
		owner.textSegments?.some(segmentHasPicture)
			? {
					...owner,
					textSegments: await Promise.all(
						owner.textSegments.map(async (segment) => {
							if (!segmentHasPicture(segment)) return segment;
							const { bulletInfo, style } = segment;
							return {
								...segment,
								...(bulletInfo && { bulletInfo: await field(bulletInfo, 'imageDataUrl') }),
								...(style && {
									style: await field(style, 'textFillBlipUrl', !!style.textFillBlipXml),
								}),
							};
						}),
					),
				}
			: owner;
	const visit = async (source: PptxElement): Promise<PptxElement> => {
		if (source.hidden) return source;
		let element = source;
		for (const key of PICTURE_FIELDS)
			if (key in element) {
				// The bitmap copy of a vector picture may be left out without loss.
				const spare = key === 'imageData' && 'svgData' in element && !!element.svgData;
				element = await field(element, key as keyof PptxElement, spare);
			}
		// A vector picture without a readable bitmap copy. A browser runs no script of an SVG shown
		// as an image and loads nothing for it.
		if (
			(element.type === 'image' || element.type === 'picture') &&
			!element.imageData &&
			element.svgData
		)
			element = { ...element, imageData: element.svgData };
		if ('shapeStyle' in element && element.shapeStyle?.fillImageUrl)
			element = { ...element, shapeStyle: await field(element.shapeStyle, 'fillImageUrl') };
		if (element.type === 'shape' || element.type === 'text') {
			element = await runs(element);
			if (element.textStyle?.textFillBlipUrl && !element.textSegments?.length)
				element = {
					...element,
					textStyle: await field(
						element.textStyle,
						'textFillBlipUrl',
						!!element.textStyle.textFillBlipXml,
					),
				};
		}
		if (element.type === 'group')
			return { ...element, children: await Promise.all(element.children.map(visit)) };
		if (element.type === 'smartArt' && element.smartArtData?.drawingShapes) {
			const drawingShapes = await Promise.all(
				element.smartArtData.drawingShapes.map((shape) => field(shape, 'fillImageUrl')),
			);
			return { ...element, smartArtData: { ...element.smartArtData, drawingShapes } };
		}
		if (element.type === 'table' && element.tableData) {
			// Most of a large table has no picture: only the cells with one are waited for and copied.
			const rows = await Promise.all(
				element.tableData.rows.map((row) =>
					row.cells.some(hasPicture)
						? Promise.all(
								row.cells.map(async (source) => {
									if (!hasPicture(source)) return source;
									const cell = await runs(source);
									return cell.style?.backgroundImageFillData
										? { ...cell, style: await field(cell.style, 'backgroundImageFillData') }
										: cell;
								}),
							).then((cells) => ({ ...row, cells }))
						: row,
				),
			);
			const { tableFill } = element.tableData;
			const background = tableFill?.image && (await field(tableFill.image, 'data'));
			return {
				...element,
				tableData: {
					...element.tableData,
					rows,
					...(background && { tableFill: { ...tableFill, image: background } }),
				},
			};
		}
		return element;
	};
	return {
		...(await field(slide, 'backgroundImage')),
		elements: await Promise.all(slide.elements.map(visit)),
	};
}
