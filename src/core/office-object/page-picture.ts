import { loadDocx } from '../docx/index';
import {
	finalReviewStructure,
	layoutDocumentModel,
	type LayoutPageBox,
} from '../docx/layout/index';
import { createEstimatedMeasurer } from '../docx/pdf-export/estimated-measurer';
import { PageSvg } from './page-svg';
import { pictureUrls, svgDocument, type OfficeObjectPicture } from './svg';

const LIMITS = {
	maxTotalBytes: 200 * 1024 * 1024,
	maxParts: 5_000,
	maxDocumentPartBytes: 25 * 1024 * 1024,
	maxDocParagraphs: 20_000,
};
/** More blocks than one page holds; the rest of a long document is not laid out. */
const PAGE_BLOCKS = 400;
/** A picture is never lower than one line of text. */
const MIN_HEIGHT_PX = 16;

/** Where the text and the drawings of the page end, below its top margin. */
function contentHeight(page: LayoutPageBox): number {
	const text = page.columns.flatMap((column) =>
		column.blocks.map((block) => block.yPx + block.heightPx),
	);
	const drawings = (page.floats ?? []).map(
		(float) => float.yPx + float.heightPx - page.marginTopPx,
	);
	const room = page.heightPx - page.marginTopPx - page.marginBottomPx;
	return Math.min(room, Math.max(MIN_HEIGHT_PX, ...text, ...drawings));
}

/**
 * The first page of a document between its margins, down to the end of its text: what Word shows of
 * a document in another one. The headers, the footers and the page itself are not part of it.
 */
export async function pagePicture(bytes: Uint8Array): Promise<OfficeObjectPicture> {
	const { model, media } = await loadDocx(bytes, { limits: LIMITS });
	const measurer = createEstimatedMeasurer();
	const { pages } = layoutDocumentModel(
		finalReviewStructure({ ...model, blocks: model.blocks.slice(0, PAGE_BLOCKS) }),
		measurer,
		{ reviewDisplayMode: 'final' },
	);
	const page = pages[0];
	if (!page) return svgDocument('', { x: 0, y: 0, w: 624, h: MIN_HEIGHT_PX });
	const paint = new PageSvg(
		measurer,
		pictureUrls((part) => media?.get(part)),
	);
	const floats = [...(page.floats ?? [])].sort(
		(a, b) => (a.relativeHeight ?? 0) - (b.relativeHeight ?? 0),
	);
	const drawn = (behind: boolean) =>
		floats
			.filter((float) => float.behindText === behind)
			.map((float) => paint.object(float, float.xPx, float.yPx))
			.join('');
	const text = page.columns
		.flatMap((column) =>
			column.blocks.map((block) =>
				paint.block(block, page.marginLeftPx + column.xPx, page.marginTopPx),
			),
		)
		.join('');
	return svgDocument(drawn(true) + text + drawn(false), {
		x: page.marginLeftPx,
		y: page.marginTopPx,
		w: page.widthPx - page.marginLeftPx - page.marginRightPx,
		h: contentHeight(page),
	});
}
