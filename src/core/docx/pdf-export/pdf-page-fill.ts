/**
 * A gradient, texture, picture or pattern page fill (`PageFill`) in the PDF, painted over the page colour
 * on every page. A fill the PDF cannot draw leaves the page colour, with a note in the report.
 */
import { pageGradientSvg, type PageFill } from '../page-fill';
import { pagePatternPng } from '../page-pattern-png';
import { pdfPictureResource } from '../../pdf/write/pdf-picture-resource';
import { paintPdfImage } from '../../pdf/write/pdf-drawing';
import { drawSvgSubtree } from '../../pdf/write/pdf-svg';
import { parseSvgMarkup } from '../../pdf/write/pdf-svg-dom';
import { PdfFallback } from '../../pdf/write/pdf-svg-style';
import { PdfVectorPage, type PdfImageResource } from '../../pdf/write/pdf-vector';

/** Paints the fill over a whole page, in the page's own PDF space (points, y up). */
export type PdfPageFillPainter = (page: PdfVectorPage) => void;

interface PageFillSources {
	partResource(partName: string): Promise<PdfImageResource | undefined>;
	note(message: string): void;
}

/** A picture's pixels are CSS pixels (96 per inch), as Word tiles a texture. */
const PT_PER_PX = 0.75;
/** Tiny textures are stretched over the page beyond this many tiles. */
const MAX_TILES = 4096;

/** The side of the picture a pattern is tiled with, in CSS pixels. */
const PATTERN_TILE_PX = 128;

const NOT_PAINTED = 'The page background fill could not be drawn, so pages show the page colour.';

/** Prepares `fill` once per export; undefined when it cannot be drawn (the note says so). */
export async function preparePdfPageFill(
	fill: PageFill | undefined,
	sources: PageFillSources,
): Promise<PdfPageFillPainter | undefined> {
	if (!fill) return undefined;
	if (fill.kind === 'pattern') {
		// A tile of several pattern repeats keeps the number of pictures on a page small.
		const repeat = Math.max(1, Math.ceil(PATTERN_TILE_PX / Math.max(fill.width, fill.height)));
		const image = pdfPictureResource(pagePatternPng(fill, repeat));
		if (!image) {
			sources.note(NOT_PAINTED);
			return undefined;
		}
		return (page) => paintPicture(page, image, true);
	}
	if (fill.kind === 'picture') {
		const image = await sources.partResource(fill.partName);
		if (!image) {
			sources.note(NOT_PAINTED);
			return undefined;
		}
		return (page) => paintPicture(page, image, fill.tile);
	}
	// The banded rectangle picture of a rectangular radial gradient has no PDF vector form.
	const svg = await parseSvgMarkup(pageGradientSvg(fill.gradient, 1, 1, true));
	if (!svg) {
		sources.note(NOT_PAINTED);
		return undefined;
	}
	try {
		drawSvgSubtree(new PdfVectorPage(10, 10), svg, new Map());
	} catch (error) {
		if (!(error instanceof PdfFallback)) throw error;
		sources.note(NOT_PAINTED);
		return undefined;
	}
	if (fill.gradient.path === 'rect')
		sources.note('A rectangular radial page gradient is drawn as a circular one.');
	return (page) => {
		page.save();
		page.concat([page.width, 0, 0, -page.height, 0, page.height]);
		drawSvgSubtree(page, svg, new Map());
		page.restore();
	};
}

function paintPicture(page: PdfVectorPage, image: PdfImageResource, tile: boolean): void {
	const width = image.width * PT_PER_PX;
	const height = image.height * PT_PER_PX;
	const columns = Math.ceil(page.width / width);
	const rows = Math.ceil(page.height / height);
	page.save();
	// Clip to the page and draw from its top left, y down, as Word tiles a texture.
	page.rect(0, 0, page.width, page.height);
	page.op('W n');
	page.concat([1, 0, 0, -1, 0, page.height]);
	if (!tile || !(columns * rows <= MAX_TILES)) {
		paint(page, image, 0, 0, page.width, page.height);
	} else {
		for (let row = 0; row < rows; row++)
			for (let column = 0; column < columns; column++)
				paint(page, image, column * width, row * height, width, height);
	}
	page.restore();
}

function paint(
	page: PdfVectorPage,
	image: PdfImageResource,
	x: number,
	y: number,
	width: number,
	height: number,
): void {
	page.save();
	paintPdfImage(page, { image, x, y, width, height, alpha: 1 });
	page.restore();
}
