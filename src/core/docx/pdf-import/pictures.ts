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
	tables: readonly { top: number; bottom: number; left: number; columns: readonly number[] }[];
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

interface Box {
	top: number;
	bottom: number;
	left: number;
	right: number;
}

/** The box a picture covers on its page. */
const boxOf = (picture: PlacedPicture): Box => ({
	top: picture.top,
	bottom: picture.top + picture.height,
	left: picture.x,
	right: picture.x + picture.width,
});

/** How far above and below a picture its column's text is looked for, points. */
const COLUMN_REACH = 60;
/** How far past the bottom margin a picture must reach to be floating, points. */
const MARGIN_REACH = 12;
/** The narrowest white gap between a picture and text that reads as a column gutter, points. */
const MIN_GUTTER = 12;

/**
 * Whether `box`, sharing rows with `picture`, sits across a column gutter from it: the picture's
 * column has text near it, the next column goes on above or below the picture's rows too, as a
 * column (lines that start on one edge), and no run of text near it enters the white band between
 * the ink of the two columns. A logo next to an address has full-width text above or below it, no
 * column text at all, or text beside it only in the picture's rows.
 */
function acrossGutter(picture: PlacedPicture, box: Box, lines: readonly Line[]): boolean {
	const right = picture.x + picture.width;
	const bottom = picture.top + picture.height;
	const after = box.left >= right + MIN_GUTTER;
	if (!after && box.right > picture.x - MIN_GUTTER) return false;
	const [gapStart, gapEnd] = after ? [right, box.left] : [box.right, picture.x];
	const near = lines.filter(
		(line) =>
			line.bottom > picture.top - COLUMN_REACH &&
			line.top < bottom + COLUMN_REACH &&
			(line.bottom <= picture.top + 2 || line.top >= bottom - 2),
	);
	// Rows of both columns share a line: their runs (fragments) show where the ink is.
	const runs = near.flatMap((line, row) =>
		line.fragments
			.filter((fragment) => fragment.text.trim())
			.map((fragment) => ({ left: fragment.x, right: fragment.x + fragment.width, row })),
	);
	const inColumn = runs.some((run) => run.left < right && run.right > picture.x);
	// The ink of the picture's column, which may run past the picture; text in the rows beside it
	// may be ragged (short lines) or indented, so the next column's ink is read above and below too.
	const columnInk = after
		? Math.max(
				right,
				...runs.filter((run) => run.left < right && run.right < gapEnd - 2).map((run) => run.right),
			)
		: Math.min(
				picture.x,
				...runs
					.filter((run) => run.right > picture.x && run.left > gapStart + 2)
					.map((run) => run.left),
			);
	// Short lines under a logo leave the gap white; an address beside it stops with its rows.
	const nextColumn = runs.filter((run) =>
		after ? run.left >= columnInk + MIN_GUTTER : run.right <= columnInk - MIN_GUTTER,
	);
	// A column of text starts its lines on one edge: two of them at least start together. A title
	// centred under a logo, or a block of right-aligned lines beside it, is not a column.
	const starts = [
		...nextColumn
			.reduce(
				(rows, run) => rows.set(run.row, Math.min(rows.get(run.row) ?? Infinity, run.left)),
				new Map<number, number>(),
			)
			.values(),
	];
	const aligned = starts.some((start, at) =>
		starts.some((other, index) => index !== at && Math.abs(other - start) <= 2),
	);
	// The gutter is the white band between the ink of the two columns: no run near the picture may
	// enter it, not even one that starts past the picture (a centred title that crosses the gap).
	const [whiteStart, whiteEnd] = after
		? [columnInk, Math.min(gapEnd, ...nextColumn.map((run) => run.left))]
		: [Math.max(gapStart, ...nextColumn.map((run) => run.right)), columnInk];
	return (
		inColumn &&
		aligned &&
		whiteEnd - whiteStart >= MIN_GUTTER &&
		!runs.some((run) => run.left < whiteEnd - 2 && run.right > whiteStart + 2)
	);
}

/**
 * Leaves background pictures, header logos and pictures drawn over text at their PDF positions
 * outside the body flow.
 */
export function anchorPagePictures(pages: PicturePage[]): Map<number, PictureBlock[]> {
	const pageAnchors = new Map<number, PictureBlock[]>();
	// The bottom margin the document gets (`sectionFor`): the room under its lowest text, which on
	// a single page, where the text stops wherever the document ends, is no deeper than the room
	// above its highest text. An inline picture cannot run past it, so one that does (a decoration
	// down to the page edge) was floating.
	const textPages = pages.flatMap((page) => {
		const boxes = [...page.lines, ...page.tables];
		return boxes.length ? [{ page, boxes }] : [];
	});
	const roomBelow = Math.min(
		...textPages.map(
			({ page, boxes }) => page.height - Math.max(...boxes.map((box) => box.bottom)),
		),
	);
	const bottomMargin =
		pages.length === 1
			? Math.min(
					roomBelow,
					...textPages.map(({ boxes }) => Math.min(...boxes.map((box) => box.top))),
				)
			: roomBelow;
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
			// A picture drawn over text (a signature across its closing lines) cannot sit in the
			// flow without pushing that text down: it keeps its place on the page, in front.
			const overText =
				!isBackground &&
				!sender.length &&
				page.lines.some(
					(line) =>
						line.top < picture.top + picture.height - 2 &&
						line.bottom > picture.top + 2 &&
						line.left < picture.x + picture.width - 2 &&
						line.right > picture.x + 2,
				);
			// Text set beside the picture (a logo next to an address, away from the header band or
			// with a single line) shares its rows: in the flow it would push that text below it.
			// Text in the next column, across a gutter, is not beside it: the columns flow apart.
			const bottom = picture.top + picture.height;
			const beside =
				!isBackground &&
				!sender.length &&
				!overText &&
				[
					...page.lines,
					...page.tables.map((table) => ({
						top: table.top,
						bottom: table.bottom,
						left: table.left,
						right: table.left + table.columns.reduce((sum, width) => sum + width, 0),
					})),
				].some(
					(box) =>
						Math.min(box.bottom, bottom) - Math.max(box.top, picture.top) > 2 &&
						!acrossGutter(picture, box, page.lines),
				);
			// Two pictures side by side (a logo next to a signature) would stack in the flow: the
			// tallest stays there and carries the rows' height, the others keep their place beside it.
			// A picture in each column of the page, across a gutter, is not beside the other: the
			// columns flow apart.
			const besidePicture =
				!isBackground &&
				!sender.length &&
				!overText &&
				page.pictures.some(
					(other, at) =>
						other !== picture &&
						other.width * other.height <= page.width * page.height * 0.5 &&
						Math.min(other.top + other.height, bottom) - Math.max(other.top, picture.top) > 2 &&
						(other.x >= picture.x + picture.width - 2 || other.x + other.width <= picture.x + 2) &&
						(other.height > picture.height ||
							(other.height === picture.height && at < page.pictures.indexOf(picture))) &&
						!(
							acrossGutter(picture, boxOf(other), page.lines) &&
							acrossGutter(other, boxOf(picture), page.lines)
						),
				);
			const pastMargin =
				!isBackground && picture.top + picture.height > page.height - bottomMargin + MARGIN_REACH;
			if (
				isBackground ||
				picture.artwork ||
				(nearTop && (aboveBody || sender.length)) ||
				overText ||
				beside ||
				besidePicture ||
				pastMargin
			) {
				anchored.push({
					...picture,
					anchor: { x: picture.x, y: picture.top, behindDoc: isBackground || !!picture.artwork },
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
