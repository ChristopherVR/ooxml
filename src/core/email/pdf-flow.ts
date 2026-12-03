// Lays the printed message out on pages: wrapped lines of styled runs, list markers, quotes,
// rules and pictures, measured with the same fonts that paint them (`staticPdfText`).

import type { PdfFontSet, PdfImageResource, PdfVectorPage } from '../pdf/write/index';
import type { EmailTextStyle } from './html-flow';

/** The PDF writer entry, loaded by `exportEmailPdf` on first use. */
export type PdfWriter = typeof import('../pdf/write/index');

export interface FlowFonts {
	fonts: PdfFontSet;
	family: string;
	monospace: string;
}

export interface Run extends EmailTextStyle {
	text: string;
	size: number;
}

export interface Box {
	width: number;
	height: number;
	margin: number;
}

const INK = { r: 0, g: 0, b: 0 };
const LINK = { r: 0.02, g: 0.39, b: 0.76 };
const RULE = { r: 0.6, g: 0.6, b: 0.6 };

const hexColor = (hex: string | undefined) =>
	hex && /^[0-9a-f]{6}$/i.test(hex)
		? {
				r: parseInt(hex.slice(0, 2), 16) / 255,
				g: parseInt(hex.slice(2, 4), 16) / 255,
				b: parseInt(hex.slice(4, 6), 16) / 255,
			}
		: undefined;

export class PdfFlow {
	readonly pages: PdfVectorPage[] = [];
	page!: PdfVectorPage;
	y = 0;
	missingGlyphs = false;
	readonly #cache = new Map<string, number>();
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
	get bottom(): number {
		return this.box.height - this.box.margin;
	}
	newPage(): void {
		if (this.pages.length >= this.maxPages)
			throw new RangeError(`The message needs more than ${this.maxPages} pages.`);
		this.page = new this.writer.PdfVectorPage(this.box.width, this.box.height);
		// Lay out in a y-down space in points, like the other exporters.
		this.page.concat([1, 0, 0, -1, 0, this.box.height]);
		this.pages.push(this.page);
		this.y = this.box.margin;
	}
	/** Start a new page unless `height` fits below the cursor (a taller box goes on a fresh page). */
	ensure(height: number): void {
		if (this.y + height > this.bottom && this.y > this.box.margin + 0.01) this.newPage();
	}
	#style(run: Run) {
		return {
			family: run.monospace ? this.fonts.monospace : this.fonts.family,
			size: run.size,
			bold: !!run.bold,
			italic: !!run.italic,
		};
	}
	measure(run: Run): number {
		const key = `${run.monospace ? 1 : 0}${run.bold ? 1 : 0}${run.italic ? 1 : 0}${run.size}|${run.text}`;
		let width = this.#cache.get(key);
		if (width === undefined) {
			width = this.writer.staticPdfText(run.text, this.#style(run), this.fonts.fonts).width;
			if (this.#cache.size < 20_000) this.#cache.set(key, width);
		}
		return width;
	}
	/** Paint one line of runs at `x`; the cursor moves down by the line height. */
	line(runs: readonly Run[], x: number, size: number): void {
		const height = size * 1.25;
		this.ensure(height);
		const baseline = this.y + size * 0.95;
		const page = this.page;
		for (const run of runs) {
			const text = this.writer.staticPdfText(run.text, this.#style(run), this.fonts.fonts);
			if (text.missingGlyphs) this.missingGlyphs = true;
			const color = run.href ? LINK : (hexColor(run.color) ?? INK);
			page.fillColor(color.r, color.g, color.b);
			text.paint(page, x, baseline);
			const width = text.width;
			if (run.underline || run.strike) {
				const at = run.strike ? baseline - run.size * 0.3 : baseline + run.size * 0.12;
				page.fillColor(color.r, color.g, color.b);
				page.rect(x, at, width, Math.max(0.5, run.size / 18));
				page.op('f');
			}
			if (run.href && /^(?:https?|mailto):/i.test(run.href) && run.href.length <= 2048) {
				const top = this.box.height - this.y;
				page.annotate({
					kind: 'link',
					rect: [x, top - height, x + width, top],
					uri: run.href,
				});
			}
			x += width;
		}
		this.y += height;
	}
	/** A horizontal rule across the content width. */
	rule(thickness = 0.75, color = RULE): void {
		this.ensure(thickness + 6);
		this.y += 3;
		this.page.fillColor(color.r, color.g, color.b);
		this.page.rect(this.left, this.y, this.contentWidth, thickness);
		this.page.op('f');
		this.y += thickness + 3;
	}
	/** A picture scaled to fit the content box, keeping its aspect ratio. */
	image(resource: PdfImageResource, x: number, maxWidth: number, width?: number, height?: number) {
		const natural = { w: (width ?? resource.width) * 0.75, h: (height ?? resource.height) * 0.75 };
		if (width && !height) natural.h = (width * 0.75 * resource.height) / resource.width;
		if (height && !width) natural.w = (height * 0.75 * resource.width) / resource.height;
		const maxHeight = this.bottom - this.box.margin;
		const scale = Math.min(1, maxWidth / natural.w, maxHeight / natural.h);
		const w = natural.w * scale;
		const h = natural.h * scale;
		if (!(w > 0 && h > 0)) return;
		this.ensure(h);
		const page = this.page;
		page.save();
		page.concat([w, 0, 0, -h, x, this.y + h]);
		page.drawImage(resource);
		page.restore();
		this.y += h + 2;
	}
}

/**
 * Break runs into lines no wider than `width`: at spaces, and inside a word only when the word
 * alone is wider than the line.
 */
export function breakLines(flow: PdfFlow, runs: readonly Run[], width: number): Run[][] {
	const lines: Run[][] = [[]];
	let used = 0;
	const push = (piece: Run, pieceWidth: number) => {
		const line = lines[lines.length - 1]!;
		const last = line.at(-1);
		if (last && sameStyle(last, piece)) last.text += piece.text;
		else line.push({ ...piece });
		used += pieceWidth;
	};
	const newLine = () => {
		trimEnd(lines[lines.length - 1]!);
		lines.push([]);
		used = 0;
	};
	for (const run of runs) {
		for (const word of run.text.match(/\S+\s*|\s+/gu) ?? []) {
			const piece = { ...run, text: word };
			const full = flow.measure(piece);
			const bare = flow.measure({ ...run, text: word.trimEnd() });
			if (used > 0 && used + bare > width) {
				newLine();
				if (!word.trim()) continue;
			}
			if (bare <= width) {
				push(piece, full);
				continue;
			}
			for (const character of word) {
				const glyph = { ...run, text: character };
				const advance = flow.measure(glyph);
				if (used > 0 && used + advance > width) newLine();
				push(glyph, advance);
			}
		}
	}
	trimEnd(lines[lines.length - 1]!);
	return lines;
}

const sameStyle = (a: Run, b: Run) =>
	a.size === b.size &&
	!!a.bold === !!b.bold &&
	!!a.italic === !!b.italic &&
	!!a.underline === !!b.underline &&
	!!a.strike === !!b.strike &&
	!!a.monospace === !!b.monospace &&
	a.color === b.color &&
	a.href === b.href;

function trimEnd(line: Run[]): void {
	while (line.length) {
		const last = line[line.length - 1]!;
		last.text = last.text.trimEnd();
		if (last.text) return;
		line.pop();
	}
}
