/**
 * Bends the letters of a WordArt SVG (`renderWordArtSvg`) between its transform's two curves, with
 * PowerPoint's glyph envelope: the lines are laid out flat, wrapped at the text rectangle's width,
 * and the outline of every glyph is mapped as one block. The core draws the lines along a path,
 * because outlines need a canvas; this replaces that drawing in place. Loaded on demand by
 * `../word-art-envelope`.
 */
import { WORD_ART_FONT, type DrawingTextWarp, type WordArtSvgOptions } from 'ooxml-core/drawingml';
import { readWarpAdjustments } from 'ooxml-core/drawingml/word-art-edit';
import { hasGlyphEnvelope } from 'ooxml-core/drawingml/text-warp';
import { buildGlyphEnvelopeBlock } from './envelope-layout';
import type { GlyphOutlineLookup } from './envelope-types';
import { traceGlyphOutlineCommands } from './glyph-trace';

const SVG = 'http://www.w3.org/2000/svg';
/** Tracing is per letter; a longer text keeps the lines along the path. */
const MAX_LETTERS = 2000;

const outlineOf: GlyphOutlineLookup = (char, font, x, y) =>
	/^\s$/u.test(char) ? [] : traceGlyphOutlineCommands(char, font, x, y);

const numbers = (value: string | null): number[] => (value ?? '').split(' ').map(Number);

/** Redraws `svg`; false, leaving it as it is, when the preset or browser has no envelope. */
export function bendWordArtSvg(svg: SVGSVGElement): boolean {
	const preset = svg.getAttribute('data-word-art-transform') ?? '';
	const group = Array.from(svg.children).find((child) => child.localName === 'g');
	if (!group || svg.hasAttribute('data-word-art-bent') || !hasGlyphEnvelope(preset)) return false;
	const [, , boxWidth = 0, boxHeight = 0] = numbers(svg.getAttribute('viewBox'));
	const {
		warp,
		insets,
		fontPx,
		wrap,
		font: own,
	} = JSON.parse(
		svg.getAttribute('data-word-art-envelope') ?? '{}',
	) as Partial<WordArtSvgOptions> & { warp?: DrawingTextWarp };
	const { left, top, right, bottom } = insets ?? { left: 0, top: 0, right: 0, bottom: 0 };
	const width = boxWidth - left - right;
	const height = boxHeight - top - bottom;
	const fontSizePx = Number(fontPx);
	if (!(width > 0 && height > 0 && fontSizePx > 0)) return false;
	const lines = Array.from(group.querySelectorAll('textPath'), (line) => line.textContent ?? '');
	if (lines.reduce((sum, line) => sum + line.length, 0) > MAX_LETTERS) return false;
	const [adjust, adjust2] = readWarpAdjustments(warp);
	const font = {
		fontFamily: own?.family ?? `${WORD_ART_FONT}, sans-serif`,
		fontSizePx,
		bold: own?.bold !== false,
		italic: own?.italic === true,
	};
	const glyphs = buildGlyphEnvelopeBlock(
		preset,
		lines.map((text) => [{ text, font, segmentIndex: 0 }]),
		width,
		height,
		'center',
		adjust,
		adjust2,
		outlineOf,
		{
			bodyInsetLeft: 0,
			bodyInsetRight: 0,
			textWrap: wrap === false ? 'none' : 'square',
		},
	).flat();
	const visible = glyphs.filter((glyph) => glyph.char.trim());
	if (!visible.length || visible.some((glyph) => glyph.outlinePath === undefined)) return false;
	const path = svg.ownerDocument.createElementNS(SVG, 'path');
	// One path, so a gradient runs across the whole text and not each letter.
	path.setAttribute('d', visible.map((glyph) => glyph.outlinePath).join(''));
	path.setAttribute('transform', `translate(${left} ${top})`);
	// The words stay in the drawing for assistive technology and anything that reads its text.
	const words = svg.ownerDocument.createElementNS(SVG, 'desc');
	words.textContent = lines.join('\n');
	group.replaceChildren(path);
	svg.prepend(words);
	svg.setAttribute('data-word-art-bent', '');
	svg.setAttribute('role', 'img');
	svg.setAttribute('aria-label', lines.join(' '));
	return true;
}
