/** Draws Office Math as SVG sized by the box model: the same numbers lay out and paint it. */
import { round, type Prim } from './omml-box';
import { layoutEquation } from './omml-box-layout';
import { escapeXml } from './omml-mathml-helpers';
import { parseOmml } from './omml-dom';
import type { OmmlNode } from './omml-node';
import type { MathTextFont } from './omml-text-font';
import { EQUATION_PLACEHOLDER, fillPlaceholders } from './equation-placeholder';

const FONT_FAMILY = "'Cambria Math','STIX Two Math','Latin Modern Math','Times New Roman',serif";

export interface EquationDrawing {
	/** Standalone `<svg>` markup painted in `currentColor`. */
	svg: string;
	widthPx: number;
	heightPx: number;
	/** How far the equation extends below the text baseline, for baseline alignment. */
	descentPx: number;
}

const escapeAttribute = (value: string): string => escapeXml(value).replace(/"/g, '&quot;');

function primMarkup(prim: Prim): string {
	switch (prim.kind) {
		case 'text': {
			const attrs = [
				`font-size="${round(prim.size)}"`,
				prim.italic ? 'font-style="italic"' : '',
				prim.bold ? 'font-weight="bold"' : '',
				prim.family ? `font-family="${escapeAttribute(prim.family)}"` : '',
				Array.from(prim.text).length > 1
					? `textLength="${round(prim.fit)}" lengthAdjust="spacing"`
					: '',
			].filter(Boolean);
			const at = prim.stretch
				? `transform="translate(${round(prim.x)} ${round(prim.y)}) scale(1 ${round(prim.stretch)})"`
				: `x="${round(prim.x)}" y="${round(prim.y)}"`;
			return `<text ${at} ${attrs.join(' ')}>${escapeXml(prim.text)}</text>`;
		}
		case 'line':
			return `<line x1="${round(prim.x1)}" y1="${round(prim.y1)}" x2="${round(prim.x2)}" y2="${round(prim.y2)}" stroke="currentColor" stroke-width="${round(prim.width)}"/>`;
		case 'rect':
			return `<rect x="${round(prim.x)}" y="${round(prim.y)}" width="${round(prim.w)}" height="${round(prim.h)}" fill="none" stroke="currentColor" stroke-width="${round(prim.width)}"/>`;
		default:
			return `<path d="${prim.d}" fill="none" stroke="currentColor" stroke-width="${round(prim.width)}" stroke-linejoin="round"/>`;
	}
}

/** Draws an already parsed OMML tree at `sizePx`. Returns undefined when it holds no content. */
export function drawOmmlTree(
	root: OmmlNode,
	sizePx: number,
	label = '',
	options: { display?: boolean; text?: MathTextFont } = {},
): EquationDrawing | undefined {
	const { box, widthPx, heightPx, descentPx } = layoutEquation(root, sizePx, options);
	if (!box.prims.length) return undefined;
	const body = box.prims.map(primMarkup).join('');
	const aria = label ? ` aria-label="${escapeAttribute(label)}"` : '';
	const svg =
		`<svg xmlns="http://www.w3.org/2000/svg" width="${widthPx}" height="${heightPx}" viewBox="0 0 ${widthPx} ${heightPx}" role="img"${aria}>` +
		`<g font-family="${FONT_FAMILY}" fill="currentColor" transform="translate(0 ${round(box.ascent)})">${body}</g></svg>`;
	return { svg, widthPx, heightPx, descentPx };
}

/**
 * Draws OMML markup (`m:oMath` or `m:oMathPara`); undefined when it cannot be read or is empty.
 * With `placeholders`, empty arguments (and an empty equation) show the box an editor shows; `text`
 * gives the fonts of normal text, which is otherwise drawn in the math font too.
 */
export function drawEquation(
	omml: string,
	sizePx: number,
	label = '',
	options: { display?: boolean; placeholders?: boolean; text?: MathTextFont } = {},
): EquationDrawing | undefined {
	try {
		const tree = parseOmml(omml);
		if (!options.placeholders) return drawOmmlTree(tree, sizePx, label, options);
		const box = { 'm:oMath': { 'm:r': { 'm:t': EQUATION_PLACEHOLDER } } };
		return (
			drawOmmlTree(fillPlaceholders(tree), sizePx, label, options) ??
			drawOmmlTree(box, sizePx, label, options)
		);
	} catch {
		return undefined;
	}
}
