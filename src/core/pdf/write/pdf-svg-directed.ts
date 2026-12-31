/**
 * Puts the text of a page SVG in the order it is drawn: right-to-left letters from the right, Arabic
 * ones joined, brackets mirrored and numbers left as they are. Each line that needs it gets spans of
 * its own, from left to right. Loaded only for a page with such text (`prepareSvgText`).
 *
 * Like the Word, Excel and e-mail writers, no `ActualText` is written: PDFium, MuPDF and Xpdf take
 * the glyphs of a page to be in the order they are drawn and put right-to-left words back into
 * reading order themselves.
 */
import { arabicForms, hasArabicLetters, type ArabicForm } from '../../text/arabic-joining';
import { bidiLevels, firstStrongDirection } from '../../text/bidi-levels';
import { visualPieces } from '../../text/bidi-pieces';
import { needsBidi, withoutBidiControls } from '../../text/bidi-scan';
import { directedRuns, needsDirectedText } from '../directed-text';
import { resolvePdfTextFont } from './pdf-drawing-font';
import type { PdfFontSet } from './pdf-embedded-font';
import { encodeWinAnsi, pdfTextWidth } from './pdf-fonts';
import { childElements, descendantElements } from './pdf-svg-dom';
import { inherited, number } from './pdf-svg-style';
import { directedText, type ShapedSpan, type SvgFontFamilyMapper } from './pdf-svg-text';

const SVG = 'http://www.w3.org/2000/svg';
/** Stands for a character of the Symbol font, whose code says nothing about its direction. */
const OBJECT = '\ufffc';
/** What the writer reads from a span itself, for a line whose text is not in a span. */
const OWN = ['letter-spacing', 'lengthAdjust', 'data-pdf-symbol', 'data-pdf-text-link'];

interface Part {
	span: Element;
	/** The characters from left to right. */
	text: string;
	/** How far the baseline is moved from that of the line. */
	shift: number;
	/** In em. */
	width: number;
	shaped?: ShapedSpan;
}

interface Writer {
	shaped: WeakMap<Element, ShapedSpan>;
	fonts: PdfFontSet;
	familyOf: SvgFontFamilyMapper;
}

const tspansOf = (element: Element) =>
	childElements(element).filter((child) => child.localName === 'tspan');

/** The form of each character of `line`, at the index where the character starts. */
function lineForms(line: string): (ArabicForm | undefined)[] {
	const byUnit: (ArabicForm | undefined)[] = [];
	if (!hasArabicLetters(line)) return byUnit;
	const chars = Array.from(line);
	let unit = 0;
	for (const [index, form] of arabicForms(chars).entries()) {
		byUnit[unit] = form;
		unit += chars[index]!.length;
	}
	return byUnit;
}

/** `text`, a run of one direction that starts at `at` in its line, as it is drawn. */
function directedParts(
	{
		span,
		text,
		at,
		shift,
		rtl,
	}: Pick<Part, 'span' | 'text' | 'shift'> & { at: number; rtl: boolean },
	forms: readonly (ArabicForm | undefined)[],
	{ fonts, familyOf }: Writer,
): Part[] {
	const weight = inherited(span, 'font-weight') ?? '';
	const style = {
		family: familyOf(inherited(span, 'font-family') ?? ''),
		size: 1,
		bold: weight === 'bold' || number(weight) >= 600,
		italic: inherited(span, 'font-style') === 'italic',
	};
	const { family, bold, italic } = style;
	const plain = (shown: string): Part => {
		const font = resolvePdfTextFont(shown, family, bold, italic, fonts);
		const width =
			font?.kind === 'standard'
				? pdfTextWidth(font.encoded, font.baseFont)
				: (font?.font ?? fonts.textLayer).width(shown);
		return { span, text: shown, shift, width };
	};
	if (!needsDirectedText(text, rtl)) return [plain(withoutBidiControls(text))];
	const own: (ArabicForm | undefined)[] = [];
	let unit = at;
	for (const char of text) {
		if (withoutBidiControls(char)) own.push(forms[unit]);
		unit += char.length;
	}
	const joined = hasArabicLetters(text) || /\p{M}/u.test(text);
	return directedRuns({ encodeWinAnsi }, text, style, fonts, rtl, own).map(
		({ face, text: shown, glyphs }) => {
			if (!face || !glyphs) return plain(shown);
			const width = glyphs.reduce((sum, { glyph }) => sum + face.glyphWidth(glyph), 0);
			// Joined letters take no letter spacing, and neither do marks.
			const count = joined ? 0 : glyphs.length;
			const font = { kind: 'embedded', font: face, named: fonts.has(family) } as const;
			return {
				span,
				text: shown,
				shift,
				width,
				shaped: { font, spacing: { glyphs }, width, count },
			};
		},
	);
}

/** The parts of a line from left to right, or `undefined` for one that is written as it stands. */
function lineParts(row: Element, spans: readonly Element[], writer: Writer): Part[] | undefined {
	let line = '';
	let shift = 0;
	const sources = spans.map((span) => {
		const source = span.textContent ?? '';
		const symbol = span.hasAttribute('data-pdf-symbol') ? source : undefined;
		const text = symbol === undefined ? source : OBJECT.repeat(source.length);
		shift += number(span.getAttribute('dy'));
		const at = line.length;
		line += text;
		return { span, text, at, shift, symbol };
	});
	const own = inherited(row, 'direction') === 'rtl' ? 'rtl' : 'ltr';
	const bidi = row.getAttribute('unicode-bidi');
	if (own === 'ltr' && (bidi === 'bidi-override' || !needsBidi(line))) return undefined;
	const plain = bidi === 'plaintext';
	const levels = bidiLevels(line, (plain && firstStrongDirection(line)) || own);
	const forms = lineForms(line);
	return visualPieces(sources, levels)
		.flatMap(({ symbol, ...piece }): Part[] =>
			symbol === undefined
				? directedParts(piece, forms, writer)
				: [{ span: piece.span, text: symbol, shift: piece.shift, width: 1 }],
		)
		.filter(({ text }) => text);
}

/** A span for each part. `leaf`: the text was in the line itself, whose other attributes apply. */
function partSpans(parts: readonly Part[], leaf: boolean, { shaped }: Writer): Element[] {
	const widths = new Map<Element, number>();
	for (const { span, width } of parts) widths.set(span, (widths.get(span) ?? 0) + width);
	let shift = 0;
	return parts.map((part) => {
		const { span } = part;
		let made: Element;
		if (leaf) {
			made = span.ownerDocument.createElementNS(SVG, 'tspan');
			for (const name of OWN) {
				const value = span.getAttribute(name);
				if (value !== null) made.setAttribute(name, value);
			}
		} else {
			made = span.cloneNode(false) as Element;
			for (const name of ['x', 'y', 'dy', 'textLength']) made.removeAttribute(name);
		}
		if (part.shift !== shift) made.setAttribute('dy', String(part.shift - shift));
		shift = part.shift;
		// A span keeps the width it was given, shared by its parts.
		const length = number(span.getAttribute('textLength'));
		if (length && span.getAttribute('lengthAdjust') === 'spacingAndGlyphs')
			made.setAttribute('textLength', String((length * part.width) / widths.get(span)! || 0));
		made.textContent = part.text;
		if (part.shaped) shaped.set(made, part.shaped);
		return made;
	});
}

/** The start of a line that runs from right to left is its right end; its spans now say so. */
function turnAnchor(row: Element, made: Element): void {
	if (inherited(row, 'direction') !== 'rtl') return;
	const anchor = inherited(row, 'text-anchor');
	made.setAttribute('direction', 'ltr');
	if (anchor !== 'middle') made.setAttribute('text-anchor', anchor === 'end' ? 'start' : 'end');
}

/** The lines of runs that follow each other until one has a place. */
function flatLines(spans: readonly Element[]): Element[][] {
	const lines: Element[][] = [];
	for (const span of spans) {
		if (!lines.length || span.hasAttribute('x') || span.hasAttribute('y')) lines.push([]);
		lines.at(-1)!.push(span);
	}
	return lines;
}

/** `row`, a `<text>` or a row of one, in display order; `undefined` when it is already. */
function directedRow(row: Element, writer: Writer): Element | undefined {
	const spans = tspansOf(row);
	const lines = spans.length ? flatLines(spans) : [[row]];
	const parts = lines.map((line) => lineParts(row, line, writer));
	if (!parts.some(Boolean)) return undefined;
	const made = row.cloneNode(false) as Element;
	turnAnchor(row, made);
	for (const [index, line] of lines.entries()) {
		const own = parts[index];
		if (!own) {
			for (const span of line) made.appendChild(span.cloneNode(true));
			continue;
		}
		const drawn = partSpans(own, !spans.length, writer);
		if (spans.length) {
			// An empty span at each end keeps the place of the line, and that of the line after it.
			const [first, last] = [line[0]!.cloneNode(false), line[0]!.cloneNode(false)] as Element[];
			first!.removeAttribute('dy');
			for (const name of ['x', 'y']) last!.removeAttribute(name);
			const moved = line.reduce((sum, span) => sum + number(span.getAttribute('dy')), 0);
			last!.setAttribute('dy', String(moved - (own.at(-1)?.shift ?? 0)));
			drawn.unshift(first!);
			drawn.push(last!);
		}
		for (const span of drawn) made.appendChild(span);
	}
	return made;
}

/**
 * A line along a path, whose letters are placed one by one from the start of the path: its text in
 * display order, a span for each part. A shaped part keeps its glyphs, so Arabic letters keep the
 * forms that join them.
 */
function directedPath(text: Element, path: Element, writer: Writer): Element | undefined {
	const parts = lineParts(path, [path], writer);
	if (!parts) return undefined;
	const made = text.cloneNode(false) as Element;
	const line = path.cloneNode(false) as Element;
	// A span for each part, with the glyphs it was shaped to: the letters are placed one by one, and
	// joined Arabic ones keep the forms they take in their word.
	for (const span of partSpans(parts, true, writer)) line.appendChild(span);
	made.appendChild(line);
	return made;
}

/**
 * Puts every line of `svg` that is not simply written from left to right in display order: the text
 * gets a copy to draw instead, inside it. To replace it would take a time that grows with the square
 * of their number in the DOM-free tree.
 */
export function directSvgText(
	svg: Element,
	shaped: Writer['shaped'],
	fonts: PdfFontSet,
	familyOf: SvgFontFamilyMapper,
): void {
	const writer: Writer = { shaped, fonts, familyOf };
	for (const text of descendantElements(svg)) {
		// Not one this was done for, nor its copy.
		if (text.localName !== 'text' || directedText(text) || text.parentElement?.localName === 'text')
			continue;
		const rows = tspansOf(text);
		const path = childElements(text).find((child) => child.localName === 'textPath');
		let made: Element | undefined;
		if (path) made = directedPath(text, path, writer);
		else if (rows.some((row) => tspansOf(row).length)) {
			made = text.cloneNode(false) as Element;
			for (const row of rows) made.appendChild(directedRow(row, writer) ?? row.cloneNode(true));
		} else made = directedRow(text, writer);
		if (made) text.appendChild(made);
	}
}
