/**
 * Line measurements the paragraph builder reads: structure element changes, faces' single line
 * heights, where words start, and the joining of a paragraph's lines into fragments.
 */
import { markerOf } from './list-markers';
import type { Fragment, Line } from './lines';

/** Whether two lines belong to different structure elements of a tagged file. */
export function elementChange(previous: Line, line: Line): boolean {
	const last = [...previous.fragments].reverse().find((fragment) => fragment.text.trim());
	const first = line.fragments.find((fragment) => fragment.text.trim());
	return (
		last?.element !== undefined && first?.element !== undefined && last.element !== first.element
	);
}

/** The first fragment of the line's text: a list marker drawn on its own is skipped (#697). */
function textFragment(line: Line): Fragment | undefined {
	const inked = line.fragments.filter((fragment) => fragment.text.trim());
	const marker = inked.length > 1 ? markerOf(line) : undefined;
	if (marker && inked[0]!.text.trim() === marker.label) return inked[1];
	return inked[0];
}

/** A face's single line height as a multiple of the font size, when it is known. */
function faceHeight(font: Fragment['font'] | undefined): number | undefined {
	if (font?.lineHeightEm !== undefined) return font.lineHeightEm;
	const family = font?.family.toLowerCase() ?? '';
	if (/^(calibri|cambria|candara|consolas|corbel|constantia)$/.test(family)) return 1.2236;
	if (/^(arial|helvetica|times new roman|courier new)$/.test(family)) return 1.15;
	return undefined;
}

/**
 * Single spacing as a multiple of the font size, when the face's line height is known. The face
 * is the item text's, not a bullet's drawn in a symbol or other face before it (#697).
 */
export function singleSpacing(line: Line): number | undefined {
	return faceHeight(textFragment(line)?.font);
}

/** Word's single line height for a line: that of its tallest run, a list marker's included. */
export function lineHeight(line: Line): number {
	const heights = line.fragments
		.filter((fragment) => fragment.text.trim())
		.map((fragment) => fragment.size * (faceHeight(fragment.font) ?? 1.17));
	return heights.length ? Math.max(...heights) : line.size * 1.17;
}

/** The part of a line's height above its baseline (the rest is below), as Word lays lines out. */
export const ASCENT_SHARE = 0.8;

/** Joins a paragraph's lines into fragments, rejoining hyphenated words and adding line spaces. */
export function joinLines(lines: Line[]): Fragment[] {
	const out: Fragment[] = [];
	lines.forEach((line, index) => {
		const fragments = line.fragments.map((fragment) => ({ ...fragment }));
		const next = lines[index + 1];
		const last = fragments[fragments.length - 1];
		if (last && next) {
			const hyphen =
				/[-\u00ad]$/.test(last.text.trimEnd()) && /^\s*[a-z\u00df-\u00ff]/.test(next.text);
			if (hyphen) last.text = last.text.trimEnd().replace(/[-\u00ad]$/, '');
			else if (!/\s$/.test(last.text)) last.text += ' ';
		}
		out.push(...fragments);
	});
	if (out.length) out[out.length - 1]!.text = out[out.length - 1]!.text.trimEnd();
	return out;
}

/** Where the words of a line after its first start, points (spread evenly over a fragment's width). */
export function wordStarts(line: Line): number[] {
	const out: number[] = [];
	line.fragments.forEach((fragment, index) => {
		const { text } = fragment;
		const at = (chars: number) => fragment.x + (fragment.width * chars) / Math.max(1, text.length);
		for (let char = 0; char < text.length; char++) {
			if (!text[char]!.trim()) continue;
			const start = char === 0 ? index > 0 : !text[char - 1]!.trim();
			if (start) out.push(at(char));
		}
	});
	return out;
}
