// Puts laid-out slices on pages and paints them: text is measured with the fonts that paint
// the page (`staticPdfText`), then rectangles, pictures and link annotations. A slice that does
// not fit below the cursor starts a new page, and one taller than a page is cut between lines.

import type { PdfFontSet, PdfVectorPage } from '../pdf/write/index';
import { withoutBidiControls } from '../text/bidi-scan';
import { directedPdfText, needsDirectedText } from '../pdf/directed-text';
import { cutSlice, type Op, type Run, type Slice } from './layout-ops';
import type { EmailPdfOptions } from './pdf-export';
import { paintBackdrop, paintBorder, paintDrawing } from './pdf-paint';

/** The PDF writer entry, loaded by `exportEmailPdf` on first use. */
export type PdfWriter = typeof import('../pdf/write/index');

export type { Run } from './layout-ops';

export interface FlowFonts {
	fonts: PdfFontSet;
	family: string;
	monospace: string;
}

export interface Box {
	width: number;
	height: number;
	margin: number;
}

const SIZES = { a4: { width: 595.28, height: 841.89 }, letter: { width: 612, height: 792 } };

/** The page the options ask for. */
export const pageSize = ({ pageSize: size = 'a4', margin = 54 }: EmailPdfOptions): Box => ({
	...(typeof size === 'object' ? size : SIZES[size]),
	margin,
});

const rgb = (hex: string) => ({
	r: parseInt(hex.slice(0, 2), 16) / 255,
	g: parseInt(hex.slice(2, 4), 16) / 255,
	b: parseInt(hex.slice(4, 6), 16) / 255,
});

export class PdfFlow {
	readonly pages: PdfVectorPage[] = [];
	page!: PdfVectorPage;
	y = 0;
	missingGlyphs = false;
	/** Set when part of a drawing could not be printed. */
	simplifiedDrawing = false;
	/** What the clip paths of all drawings of the message may write, on whatever page they are. */
	readonly #clipWork = { left: 500_000 };
	/** What the repeating gradients of all of them may be written out into. */
	readonly #spreadWork = { stops: 200_000, margin: 0 };
	readonly #cache = new Map<string, number>();
	readonly #families = new Map<string, string>();
	constructor(
		readonly writer: PdfWriter,
		readonly box: Box,
		readonly fonts: FlowFonts,
		readonly maxPages: number,
	) {
		this.newPage();
	}
	get left(): number {
		return this.box.margin;
	}
	get contentWidth(): number {
		return this.box.width - 2 * this.box.margin;
	}
	get contentHeight(): number {
		return this.box.height - 2 * this.box.margin;
	}
	get bottom(): number {
		return this.box.height - this.box.margin;
	}
	newPage(): void {
		if (this.pages.length >= this.maxPages)
			throw new RangeError(`The message needs more than ${this.maxPages} pages.`);
		this.page = new this.writer.PdfVectorPage(this.box.width, this.box.height);
		this.page.clipWork = this.#clipWork;
		this.page.spreadWork = this.#spreadWork;
		// Lay out in a y-down space in points, like the other exporters.
		this.page.concat([1, 0, 0, -1, 0, this.box.height]);
		this.pages.push(this.page);
		this.y = this.box.margin;
	}
	/**
	 * The family to write a run in: a listed family when `fonts` supplies it, else the default
	 * family when supplied (so PDF/A stays fully embedded), else the listed one, which a standard
	 * PDF font stands in for.
	 */
	family(run: Pick<Run, 'family' | 'monospace'>): string {
		if (run.monospace) return this.fonts.monospace;
		const listed = run.family;
		if (!listed) return this.fonts.family;
		let family = this.#families.get(listed);
		if (family === undefined) {
			const set = this.fonts.fonts;
			family = set.has(listed) || !set.has(this.fonts.family) ? listed : this.fonts.family;
			if (/^\s*(sans-serif|system-ui|inherit|initial)\s*$/i.test(listed))
				family = this.fonts.family;
			if (this.#families.size < 1000) this.#families.set(listed, family);
		}
		return family;
	}
	#text(run: Run, scale = 1) {
		const style = this.#style(run, scale);
		return needsDirectedText(run.text, !!run.rtl)
			? directedPdfText(this.writer, run.text, style, this.fonts.fonts, !!run.rtl)
			: this.writer.staticPdfText(withoutBidiControls(run.text), style, this.fonts.fonts);
	}
	#style(run: Run, scale = 1) {
		return {
			family: this.family(run),
			size: run.size * scale,
			bold: !!run.bold,
			italic: !!run.italic,
		};
	}
	measure(run: Run): number {
		const key = `${run.monospace ? 1 : 0}${run.bold ? 1 : 0}${run.italic ? 1 : 0}${run.size}|${run.family ?? ''}|${run.text}`;
		let width = this.#cache.get(key);
		if (width === undefined) {
			width = this.#text(run).width;
			if (this.#cache.size < 20_000) this.#cache.set(key, width);
		}
		return width;
	}
	/** Put `slice` on the page below the cursor, scaled by `scale`, from the content's left edge. */
	place(slice: Slice, scale = 1): void {
		let current = slice;
		for (;;) {
			const height = current.height * scale;
			if (!current.ops.length) {
				// Blank space never starts a page.
				this.y = Math.min(this.y + height, this.bottom);
				return;
			}
			if (this.y + height <= this.bottom + 0.01) {
				this.#paint(current.ops, scale);
				this.y += height;
				return;
			}
			const atTop = this.y <= this.box.margin + 0.01;
			if (
				!atTop &&
				(height <= this.contentHeight || this.bottom - this.y < this.contentHeight * 0.15)
			) {
				this.newPage();
				continue;
			}
			const [first, rest] = cutSlice(current, (this.bottom - this.y) / scale);
			if (!first.ops.length && !atTop) {
				this.newPage();
				continue;
			}
			this.#paint(first.ops, scale);
			this.newPage();
			current = rest;
		}
	}
	#paint(ops: readonly Op[], scale: number): void {
		const page = this.page;
		const left = this.left;
		const top = this.y;
		for (const op of ops) {
			const x = left + op.x * scale;
			const y = top + op.y * scale;
			if (op.kind === 'rect' && op.border) {
				paintBorder(page, op.border, op.color, { x, y, w: op.w * scale, h: op.h * scale });
			} else if (op.kind === 'rect') {
				const color = rgb(op.color);
				page.fillColor(color.r, color.g, color.b);
				page.rect(x, y, op.w * scale, op.h * scale);
				page.op('f');
			} else if (op.kind === 'backdrop') {
				const tile = op.tile;
				const placed = {
					x: left + tile.x * scale,
					y: top + tile.y * scale,
					w: tile.w * scale,
					h: tile.h * scale,
				};
				paintBackdrop(this.writer, page, op, { x, y, w: op.w * scale, h: op.h * scale }, placed);
			} else if (op.kind === 'text') {
				const text = this.#text(op.run, scale);
				if (text.missingGlyphs) this.missingGlyphs = true;
				const color = rgb(op.color);
				page.fillColor(color.r, color.g, color.b);
				text.paint(page, x, y);
			} else if (op.kind === 'image') {
				const w = op.w * scale;
				const h = op.h * scale;
				page.save();
				page.concat([w, 0, 0, -h, x, y + h]);
				page.drawImage(op.resource);
				page.restore();
			} else if (op.kind === 'drawing') {
				const area = { x, y, w: op.w * scale, h: op.h * scale };
				const family = (listed: string) => this.family({ family: listed });
				if (!paintDrawing(this.writer, page, op.drawing, area, this.fonts.fonts, family))
					this.simplifiedDrawing = true;
			} else if (/^(?:https?|mailto):/i.test(op.uri) && op.uri.length <= 2048) {
				const pdfTop = this.box.height - y;
				page.annotate({
					kind: 'link',
					rect: [x, pdfTop - op.h * scale, x + op.w * scale, pdfTop],
					uri: op.uri,
				});
			}
		}
	}
}
