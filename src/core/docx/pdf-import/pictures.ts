import type { Line } from './lines';
import type { PictureBlock } from './package';
import { subLine } from './sublines';

type PlacedPicture = PictureBlock & { x: number };

interface PicturePage {
	index: number;
	width: number;
	height: number;
	lines: Line[];
	pictures: PlacedPicture[];
	tables: readonly { top: number }[];
	scanned?: true;
}

/** A run of right-aligned sender lines alongside a top-margin picture. */
function senderLines(picture: PlacedPicture, lines: readonly Line[]): Line[] {
	const right = picture.x + picture.width;
	const bottom = picture.top + picture.height;
	const sender: Line[] = [];
	let beside = 0;
	for (const line of lines) {
		// Exclude a stray blank fragment between the image and the start of the text.
		const ink = subLine(line, line.fragments, true);
		if (!ink || ink.left < right || ink.bottom < picture.top) break;
		const previous = sender.at(-1);
		if (
			previous
				? Math.abs(ink.right - previous.right) > 4 || ink.top - previous.bottom > 2 * ink.size
				: ink.top >= bottom
		)
			break;
		if (ink.top < bottom) beside++;
		sender.push({ ...ink, senderLine: true });
	}
	return beside >= 2 ? sender : [];
}

/** Leaves background pictures and header logos at their PDF positions outside the body flow. */
export function anchorPagePictures(pages: PicturePage[]): Map<number, PictureBlock[]> {
	const pageAnchors = new Map<number, PictureBlock[]>();
	for (const page of pages) {
		if (page.scanned || (!page.lines.length && !page.tables.length)) continue;
		const bodyTop = Math.min(
			...page.lines.map((line) => line.top),
			...page.tables.map((table) => table.top),
		);
		const kept: PlacedPicture[] = [];
		const anchored: PictureBlock[] = [];
		for (const picture of page.pictures) {
			const isBackground = picture.width * picture.height > page.width * page.height * 0.5;
			const nearTop = !isBackground && picture.top < page.height * 0.15;
			const aboveBody = picture.top + picture.height <= bodyTop + 2 && picture.top < bodyTop - 4;
			const sender = nearTop && !aboveBody ? senderLines(picture, page.lines) : [];
			if (isBackground || (nearTop && (aboveBody || sender.length))) {
				anchored.push({
					...picture,
					anchor: { x: picture.x, y: picture.top, behindDoc: isBackground },
				});
				if (sender.length) page.lines.splice(0, sender.length, ...sender);
			} else kept.push(picture);
		}
		if (anchored.length) {
			page.pictures = kept;
			pageAnchors.set(page.index, anchored);
		}
	}
	return pageAnchors;
}
