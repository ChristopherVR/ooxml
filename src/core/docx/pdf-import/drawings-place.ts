/**
 * Turns each page's drawing source into drawings, anchors them to the page's paragraphs and notes
 * on the page what was rebuilt and what was left out.
 */
import {
	attachDrawingText,
	MAX_PIECES,
	MAX_SEGMENTS,
	pageDrawings,
	withoutNoteSeparators,
	type DrawingSource,
	type VectorDrawing,
} from './drawings';
import { attachDrawings } from './floats';
import type { FlowItem } from './flow';
import type { Line, ParagraphFrame } from './lines';
import type { SectionLayout } from './package';
import type { ParagraphBlock } from './paragraphs';
import type { TableBlock } from './tables';

const shapes = (count: number) => `${count} shape${count === 1 ? '' : 's'}`;

export interface PreparedPageDrawings {
	drawings: VectorDrawing[];
	pieces: number;
	leftOut: number;
	overLimit: number;
}

/** Builds each page's drawings and moves lines enclosed inside shapes into those shapes. */
export function prepareDrawings(
	pages: {
		index: number;
		width: number;
		height: number;
		lines: Line[];
		drawing: DrawingSource;
		tables: TableBlock[];
	}[],
	notes: readonly { lines: readonly Line[] }[],
	bodySize: number,
): Map<number, PreparedPageDrawings> {
	const noteTops = new Map<number, number>();
	for (const line of notes.flatMap((note) => note.lines))
		noteTops.set(line.page, Math.min(noteTops.get(line.page) ?? Infinity, line.top));
	const prepared = new Map<number, PreparedPageDrawings>();
	for (const page of pages) {
		const source = withoutNoteSeparators(
			page.drawing,
			noteTops.get(page.index),
			bodySize,
			page.width,
		);
		const { drawings, pieces, overLimit } = pageDrawings(page.index, source);
		let paragraphPieces = 0;
		const remaining = drawings.filter((drawing) => {
			const overlapsTable = page.tables.some(
				(table) =>
					table.top < drawing.y + drawing.height &&
					table.bottom > drawing.y &&
					table.left < drawing.x + drawing.width &&
					table.left + table.columns.reduce((sum, width) => sum + width, 0) > drawing.x,
			);
			if (overlapsTable || !applyParagraphFrame(drawing, page.lines)) return true;
			paragraphPieces += drawing.pieces.length;
			return false;
		});
		page.lines = attachDrawingText(remaining, page.lines, page.width * page.height, page.width);
		prepared.set(page.index, {
			drawings: remaining,
			pieces: pieces - paragraphPieces,
			leftOut: source.leftOut,
			overLimit,
		});
	}
	return prepared;
}

const BORDER_BAND = 5;

/**
 * Recognises a hollow 4-sided rectangular frame (whether drawn as 1 stroked rect, 4 lines/thin
 * rects, or mitered perimeter polygons like Word's `w:pBdr` export).
 */
function boxBorderOf(drawing: VectorDrawing): { color: string; sizePt: number } | undefined {
	if (drawing.width < 20 || drawing.height < 8 || !drawing.pieces.length) return undefined;
	const x0 = drawing.x;
	const y0 = drawing.y;
	const x1 = drawing.x + drawing.width;
	const y1 = drawing.y + drawing.height;
	let top = false;
	let bottom = false;
	let left = false;
	let right = false;
	let color: string | undefined;
	const thicknesses: number[] = [];

	const onPerimeter = (px: number, py: number) =>
		Math.abs(px - x0) <= BORDER_BAND ||
		Math.abs(px - x1) <= BORDER_BAND ||
		Math.abs(py - y0) <= BORDER_BAND ||
		Math.abs(py - y1) <= BORDER_BAND;

	for (const piece of drawing.pieces) {
		if (
			piece.textLines?.length ||
			piece.gradient ||
			piece.patternFill ||
			(piece.fillAlpha ?? 1) < 1 ||
			(piece.strokeAlpha ?? 1) < 1
		)
			return undefined;
		const pw = piece.x1 - piece.x0;
		const ph = piece.y1 - piece.y0;
		const pieceColor = piece.stroke ?? piece.fill;
		if (!pieceColor) return undefined;
		if (color !== undefined && color !== pieceColor) return undefined;
		color = pieceColor;

		if (!piece.fill && piece.stroke && piece.geometry.kind === 'rect') {
			if (
				Math.abs(piece.x0 - x0) <= BORDER_BAND &&
				Math.abs(piece.x1 - x1) <= BORDER_BAND &&
				Math.abs(piece.y0 - y0) <= BORDER_BAND &&
				Math.abs(piece.y1 - y1) <= BORDER_BAND
			) {
				top = bottom = left = right = true;
				if (piece.lineWidth > 0) thicknesses.push(piece.lineWidth);
				continue;
			}
		}
		const isHoriz = ph <= BORDER_BAND;
		const isVert = pw <= BORDER_BAND;
		if (isHoriz && Math.abs(piece.y0 - y0) <= BORDER_BAND) {
			top = true;
			thicknesses.push(piece.stroke ? piece.lineWidth || ph : ph);
			continue;
		}
		if (isHoriz && Math.abs(piece.y1 - y1) <= BORDER_BAND) {
			bottom = true;
			thicknesses.push(piece.stroke ? piece.lineWidth || ph : ph);
			continue;
		}
		if (isVert && Math.abs(piece.x0 - x0) <= BORDER_BAND) {
			left = true;
			thicknesses.push(piece.stroke ? piece.lineWidth || pw : pw);
			continue;
		}
		if (isVert && Math.abs(piece.x1 - x1) <= BORDER_BAND) {
			right = true;
			thicknesses.push(piece.stroke ? piece.lineWidth || pw : pw);
			continue;
		}
		// Perimeter-only custom path (e.g. a hollow frame polygon from Word's `w:pBdr`).
		if (piece.geometry.kind === 'path' && piece.geometry.segments.length >= 4) {
			let allOnEdge = true;
			for (const seg of piece.geometry.segments) {
				if (seg.op === 'Z') continue;
				if (seg.op === 'C') {
					allOnEdge = false;
					break;
				}
				if (!onPerimeter(seg.x, seg.y)) {
					allOnEdge = false;
					break;
				}
			}
			if (!allOnEdge) return undefined;
			if (Math.abs(piece.y0 - y0) <= BORDER_BAND) top = true;
			if (Math.abs(piece.y1 - y1) <= BORDER_BAND) bottom = true;
			if (Math.abs(piece.x0 - x0) <= BORDER_BAND) left = true;
			if (Math.abs(piece.x1 - x1) <= BORDER_BAND) right = true;
			if (piece.lineWidth > 0) thicknesses.push(piece.lineWidth);
			continue;
		}
		return undefined;
	}
	if (!(top && bottom && left && right) || !color) return undefined;
	const raw = thicknesses.length ? Math.min(...thicknesses.filter((t) => t > 0)) : 1;
	const sizePt = Number.isFinite(raw) ? Math.min(6, Math.max(0.25, raw)) : 1;
	return { color, sizePt };
}

/** A shared Word border can contain one fill band per paragraph. */
function applyParagraphFrame(drawing: VectorDrawing, lines: readonly Line[]): boolean {
	const right = drawing.x + drawing.width;
	const bottom = drawing.y + drawing.height;
	const inside = lines.filter((line) => line.baseline >= drawing.y && line.baseline < bottom);
	const first = inside[0];
	const last = inside.at(-1);
	if (
		!first ||
		!last ||
		inside.length < 2 ||
		first.top - drawing.y > 16 ||
		bottom - last.bottom > 16 ||
		inside.some(
			(line) => line.paragraphFrame || line.left < drawing.x - 2 || line.right > right + 2,
		)
	)
		return false;

	const fills = drawing.pieces.filter(
		(piece) =>
			piece.geometry.kind === 'rect' &&
			piece.fill &&
			!/^#f{6}$/i.test(piece.fill) &&
			!piece.stroke &&
			!piece.gradient &&
			!piece.patternFill &&
			(piece.fillAlpha ?? 1) === 1 &&
			piece.y1 - piece.y0 > BORDER_BAND &&
			piece.x0 <= drawing.x + BORDER_BAND &&
			piece.x1 >= right - BORDER_BAND,
	);
	const border = boxBorderOf({
		...drawing,
		pieces: drawing.pieces.filter((piece) => !fills.includes(piece)),
	});
	if (!border) return false;
	const base: ParagraphFrame = {
		left: drawing.x + 6,
		right: right - 6,
		border: { ...border, spacePt: 4 },
	};
	const bands = new Map(
		fills.map((fill): [typeof fill, ParagraphFrame] => [
			fill,
			{ ...base, ...(fill.fill ? { shading: fill.fill } : {}) },
		]),
	);
	const matches = inside.map((line) =>
		fills.find((fill) => line.baseline >= fill.y0 && line.baseline < fill.y1),
	);
	if (fills.length && matches.some((fill) => !fill)) return false;
	inside.forEach((line, index) => {
		const fill = matches[index];
		line.paragraphFrame = (fill && bands.get(fill)) ?? base;
	});
	return true;
}

/** Recognises a solid-filled, unstroked rectangle backing a paragraph (`w:shd`, #609). */
function shadingFillOf(drawing: VectorDrawing): string | undefined {
	if (drawing.pieces.length !== 1 || drawing.width < 20 || drawing.height < 8) return undefined;
	const piece = drawing.pieces[0]!;
	if (
		piece.geometry.kind !== 'rect' ||
		!piece.fill ||
		piece.stroke ||
		piece.gradient ||
		piece.patternFill ||
		piece.textLines?.length ||
		/^#f{6}$/i.test(piece.fill)
	)
		return undefined;
	return piece.fill;
}

/**
 * Converts page-anchored box frames around a single body paragraph into `w:pBdr` (#575) and
 * filled backing rectangles into `w:shd` (#609).
 */
function applyParagraphDecorations(
	pageIndex: number,
	entry: PreparedPageDrawings,
	blocks: FlowItem[],
): void {
	if (!entry.drawings.length) return;
	const pageParagraphs = blocks.filter(
		(block): block is ParagraphBlock =>
			block.kind === 'paragraph' && block.page === pageIndex && block.lines.length > 0,
	);
	if (!pageParagraphs.length) return;
	const pageTables = blocks.filter(
		(block): block is TableBlock => block.kind === 'table' && block.page === pageIndex,
	);
	const kept: VectorDrawing[] = [];
	for (const drawing of entry.drawings) {
		const border = boxBorderOf(drawing);
		const shading = border ? undefined : shadingFillOf(drawing);
		if (!border && !shading) {
			kept.push(drawing);
			continue;
		}
		const dTop = drawing.y;
		const dBottom = drawing.y + drawing.height;
		const dLeft = drawing.x;
		const dRight = drawing.x + drawing.width;
		const hitsTable = pageTables.some(
			(table) => table.bottom >= dTop - 2 && table.top <= dBottom + 2,
		);
		if (hitsTable) {
			kept.push(drawing);
			continue;
		}
		const overlapping = pageParagraphs.filter((para) => {
			const pTop = Math.min(...para.lines.map((l) => l.top));
			const pBottom = Math.max(...para.lines.map((l) => l.bottom));
			return pBottom >= dTop - 2 && pTop <= dBottom + 2;
		});
		if (overlapping.length !== 1) {
			kept.push(drawing);
			continue;
		}
		const para = overlapping[0]!;
		const pTop = Math.min(...para.lines.map((l) => l.top));
		const pBottom = Math.max(...para.lines.map((l) => l.bottom));
		const pLeft = Math.min(...para.lines.map((l) => l.left));
		const pRight = Math.max(...para.lines.map((l) => l.right));
		const encloses =
			pTop >= dTop - 3 &&
			pBottom <= dBottom + 3 &&
			pLeft >= dLeft - 6 &&
			pRight <= dRight + 6 &&
			dTop >= pTop - 16 &&
			dBottom <= pBottom + 16;
		if (!encloses) {
			kept.push(drawing);
			continue;
		}
		if (border) para.border = border;
		if (shading) para.shading = shading;
		entry.pieces = Math.max(0, entry.pieces - drawing.pieces.length);
	}
	entry.drawings = kept;
}

export function placeDrawings(
	pages: { index: number; width: number; drawing: DrawingSource; notes: string[] }[],
	notes: readonly { lines: readonly Line[] }[],
	blocks: FlowItem[],
	sections: SectionLayout[],
	bodySize: number,
	prepared?: Map<number, PreparedPageDrawings>,
): void {
	const noteTops = new Map<number, number>();
	if (!prepared)
		for (const line of notes.flatMap((note) => note.lines))
			noteTops.set(line.page, Math.min(noteTops.get(line.page) ?? Infinity, line.top));
	for (const page of pages) {
		const entry =
			prepared?.get(page.index) ??
			(() => {
				const source = withoutNoteSeparators(
					page.drawing,
					noteTops.get(page.index),
					bodySize,
					page.width,
				);
				return { ...pageDrawings(page.index, source), leftOut: source.leftOut };
			})();
		applyParagraphDecorations(page.index, entry, blocks);
		attachDrawings(blocks, sections, entry.drawings, bodySize);
		if (entry.pieces) {
			const hasShapeText = entry.drawings.some((d) =>
				d.pieces.some((p) => (p.textLines?.length ?? 0) > 0),
			);
			page.notes.push(
				hasShapeText
					? `Vector drawings (${shapes(entry.pieces)}) became Word drawings placed where the PDF drew them.`
					: `Vector drawings (${shapes(entry.pieces)}) became Word drawings placed where the PDF drew them, behind the text; text in them stays ordinary text.`,
			);
		}
		if (entry.leftOut)
			page.notes.push(
				`Vector drawings (${shapes(entry.leftOut)}) were left out: they use unsupported pattern fills or non-rectangular clipping paths.`,
			);
		if (entry.overLimit)
			page.notes.push(
				`Vector drawings (${shapes(entry.overLimit)}) were left out: a page converts at most ${MAX_PIECES} shapes (${MAX_SEGMENTS} path segments).`,
			);
	}
}
