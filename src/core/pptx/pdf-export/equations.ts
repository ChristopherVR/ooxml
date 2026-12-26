/**
 * Equations as vectors in a PDF: the drawing of the SVG export, with every character in a font that
 * the PDF can write. Loaded on demand.
 */
import { glyphEm } from '../../math/omml-box';
import { escapeXmlText } from '../../math/omml-mathml-helpers';
import { resolvePdfTextFont } from '../../pdf/write/pdf-drawing-font';
import type { PdfFontSet } from '../../pdf/write/pdf-embedded-font';
import { unicodeToSymbolCode } from '../../text/symbol-fonts';
import { drawPptxEquation } from '../converter/static-equation';
import type { SvgEquationPainter } from '../converter/svg-text-runs';

const TEXT = /<text ([^>]*)>([^<]*)<\/text>/gu;
const FAMILY = /<g font-family="([^"]*)"/u;
/** What the standard Symbol font has at the code of ASCII; its letters are Greek. */
const SHARED_WITH_SYMBOL = /^[\s\d!#%&()+,./:;<=>?[\]_{|}]$/u;
/** The arrows of Symbol are wider than the room an equation gives them (Adobe's metrics, in em). */
const ARROWS: Readonly<Record<string, number>> = {
	'←': 0.987,
	'→': 0.987,
	'↔': 1.042,
	'⇐': 0.987,
	'⇒': 0.987,
	'⇔': 1.042,
};
/** Each longer piece is looked at again from its start. */
const MAX_PIECE = 100;
const ENTITIES: Readonly<Record<string, string>> = { amp: '&', lt: '<', gt: '>', quot: '"' };

/** The code of `character` in the standard Symbol font, as two hexadecimal digits. */
function symbolCode(character: string): string | undefined {
	const code = SHARED_WITH_SYMBOL.test(character)
		? character.charCodeAt(0)
		: unicodeToSymbolCode('Symbol', character);
	return code === undefined ? undefined : (code & 0xff).toString(16).padStart(2, '0');
}

interface Piece {
	text: string;
	/** The codes of the Symbol font, when no other font has the text. */
	symbols: string;
	/** How much narrower its glyph is drawn; such a piece is one character. */
	scale?: number;
}

/** `text` in pieces that one font can write each, or `undefined` when a character has none. */
function writablePieces(
	text: string,
	canWrite: (text: string) => boolean,
	mayUseSymbol: boolean,
): readonly Piece[] | undefined {
	if (canWrite(text)) return [{ text, symbols: '' }];
	const pieces: Piece[] = [];
	const joins = (last: Piece, character: string, symbol: string) =>
		symbol
			? Boolean(last.symbols) && !last.scale
			: !last.symbols && last.text.length < MAX_PIECE && canWrite(last.text + character);
	for (const character of text) {
		const symbol = canWrite(character) ? '' : mayUseSymbol ? symbolCode(character) : undefined;
		if (symbol === undefined) return undefined;
		const last = pieces.at(-1);
		const arrow = symbol ? ARROWS[character] : undefined;
		if (arrow) {
			const scale = Math.round((glyphEm(character, false) / arrow) * 1000) / 1000;
			pieces.push({ text: character, symbols: symbol, scale });
		} else if (last && joins(last, character, symbol)) {
			last.text += character;
			last.symbols += symbol;
		} else pieces.push({ text: character, symbols: symbol });
	}
	return pieces;
}

/**
 * Draws the equations of a slide with the fonts of the PDF. One with a character that no font has
 * keeps its stand-in text, and `onUnwritable` is told.
 */
export function pdfEquationPainter(
	fonts: PdfFontSet,
	onUnwritable: () => void,
): SvgEquationPainter {
	return (equation, size, scale) => {
		const drawing = drawPptxEquation(equation, size, scale);
		if (!drawing) return undefined;
		const family = FAMILY.exec(drawing.svg)?.[1] ?? '';
		let writable = true;
		const svg = drawing.svg.replace(TEXT, (markup, attributes: string, escaped: string) => {
			const text = escaped.replace(/&(\w+);/gu, (all, name: string) => ENTITIES[name] ?? all);
			const bold = attributes.includes('font-weight="bold"');
			const italic = attributes.includes('font-style="italic"');
			const pieces = writablePieces(
				text,
				(part) => resolvePdfTextFont(part, family, bold, italic, fonts) !== undefined,
				// PDF/A takes no font that is not in the file.
				!fonts.embedAll,
			);
			if (!pieces) writable = false;
			if (!pieces || (pieces.length === 1 && !pieces[0]?.symbols)) return markup;
			const spans = pieces.map((piece) => {
				const symbols = piece.symbols && ` data-pdf-symbol="${piece.symbols}"`;
				const scale = piece.scale ? ` data-pdf-symbol-scale="${piece.scale}"` : '';
				return `<tspan${symbols}${scale}>${escapeXmlText(piece.text)}</tspan>`;
			});
			return `<text ${attributes}>${spans.join('')}</text>`;
		});
		if (writable) return { ...drawing, svg };
		onUnwritable();
		return undefined;
	};
}
