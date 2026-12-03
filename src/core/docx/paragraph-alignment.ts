// Canonical modern DOCX implementation; legacy CFB codecs live in ole2.
// The single `w:pPr/w:jc` parser shared by direct paragraphs, styles and docDefaults.
import type { StJc } from './generated/wml-simple-types';
import { isStJc } from './generated/wml-simple-types';
import type { Paragraph } from './model';
import { enumValue } from './parse-diagnostics';
import { onOffElement } from './simple-types';
import { first, getW, type XmlElement } from './xml';

export type ParagraphAlign = 'left' | 'center' | 'right' | 'justify';

function sideForDirection(side: 'left' | 'right', rtl: boolean): 'left' | 'right' {
	if (!rtl) return side;
	return side === 'left' ? 'right' : 'left';
}

/** Maps a Word `ST_Jc` value to the renderer's physical alignment. */
export function alignFromJustification(jc: StJc, rtl: boolean): ParagraphAlign | undefined {
	switch (jc) {
		case 'center':
			return jc;
		case 'left':
		case 'start':
			return sideForDirection('left', rtl);
		case 'right':
		case 'end':
			return sideForDirection('right', rtl);
		case 'both':
		case 'distribute':
		case 'thaiDistribute':
		case 'mediumKashida':
		case 'highKashida':
		case 'lowKashida':
			return 'justify';
		default:
			return undefined; // numTab aligns to the list tab and has no plain equivalent.
	}
}

/**
 * The `w:jc` value to write. `justification` (the exact value read from the file) is only
 * authoritative while `align` still equals what it implies; once an editor changes `align` alone,
 * the stale `justification` is ignored and `align` is written.
 */
export function paragraphJustification(
	paragraph: Paragraph,
	direction = paragraph.direction,
): StJc | undefined {
	const { align, justification } = paragraph;
	if (
		justification &&
		alignFromJustification(justification, paragraph.direction === 'rtl') === align
	)
		return justification;
	if (align === 'justify') return 'both';
	if (direction === 'rtl' && (align === 'left' || align === 'right'))
		return align === 'left' ? 'right' : 'left';
	return align;
}

export interface ParsedJustification {
	/** Renderer alignment derived from `justification` and the local `w:bidi`. */
	align?: ParagraphAlign;
	/** The exact `ST_Jc` value read from the file, kept so it round-trips unchanged. */
	justification?: StJc;
}

/** Parses `w:jc` in a `w:pPr`; invalid values are dropped with a parse warning. */
export function parseJustification(pPr: XmlElement | undefined): ParsedJustification {
	const justification = enumValue(isStJc, getW(first(pPr, 'jc'), 'val'), 'w:jc');
	if (!justification) return {};
	const align = alignFromJustification(justification, onOffElement(first(pPr, 'bidi')) === true);
	return { justification, ...(align ? { align } : {}) };
}
