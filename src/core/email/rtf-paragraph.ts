// The paragraphs of an RTF body as HTML: alignment, indents and spacing, and the frame that
// paragraphs in a row with the same borders share.

import { RTF_SIDE_NAMES, type RtfBorder, type RtfSide } from './rtf-border';

/** A paragraph's formatting, in twips. */
export interface RtfParagraph {
	align?: 'center' | 'right' | 'justify';
	left?: number;
	right?: number;
	before?: number;
	after?: number;
	/** How many tables the paragraph is in (`\itap`), when it says so. */
	depth?: number;
	/** The border of each side, and the line between paragraphs that share their borders (`btw`). */
	borders?: { readonly [side in RtfSide | 'btw']?: RtfBorder };
}

const points = (twips: number | undefined) => `${Math.round((twips ?? 0) / 2) / 10}pt`;

/** The CSS of a paragraph's formatting, its margins always set (RTF has no default spacing). */
function paragraphCss(para: RtfParagraph): string {
	const css = [`margin:${points(para.before)} 0 ${points(para.after)}`];
	if (para.align) css.push(`text-align:${para.align}`);
	if (para.left && para.left > 0) css.push(`margin-left:${points(para.left)}`);
	if (para.right && para.right > 0) css.push(`margin-right:${points(para.right)}`);
	return css.join(';').replace(/\b0pt\b/g, '0');
}

/** A border and the room between it and the text, as CSS. */
function borderCss(border: RtfBorder | undefined, name: string): string {
	if (!border?.css) return '';
	const space = border.space ? `;padding-${name}:${border.space}pt` : '';
	return `;border-${name}:${border.css}${space}`;
}

/** Gathers paragraphs with the same borders and indents, which one frame goes around. */
export class RtfFrame {
	#key = '';
	#borders = '';
	#paragraphs: { para: RtfParagraph; html: string }[] = [];
	/** The HTML of what the paragraph ends: the frame before it, and the paragraph if it has none. */
	add(para: RtfParagraph, html: string): string {
		const { borders, left, right } = para;
		const css = borders ? RTF_SIDE_NAMES.map(([side, name]) => borderCss(borders[side], name)) : [];
		const own = css.join('');
		const key = own && [own, borders?.btw?.css, left, right].join();
		const before = key === this.#key ? '' : this.end();
		if (!key) return `${before}<p style="${paragraphCss(para)}">${html}</p>`;
		[this.#key, this.#borders] = [key, own];
		// The reader goes on changing `para` for the paragraphs after this one.
		this.#paragraphs.push({ para: { ...para }, html });
		return before;
	}
	end(): string {
		const all = this.#paragraphs;
		const css = this.#borders;
		[this.#key, this.#borders, this.#paragraphs] = ['', '', []];
		const first = all[0]?.para;
		if (!first) return '';
		// The space above the first paragraph and below the last one is outside the frame.
		const { before: _before, after: _after, align: _align, ...indents } = first;
		const outer = { ...indents, ...pick(first, 'before'), ...pick(all.at(-1)!.para, 'after') };
		const inner = all.map(({ para, html }, index) => {
			const between = index ? borderCss(para.borders?.btw, 'top') : '';
			const own: RtfParagraph = {
				...(para.align && { align: para.align }),
				...(index && pick(para, 'before')),
				...(index < all.length - 1 && pick(para, 'after')),
			};
			return `<p style="${paragraphCss(own)}${between}">${html}</p>`;
		});
		return `<div style="${paragraphCss(outer)}${css}">${inner.join('')}</div>`;
	}
}

const pick = (para: RtfParagraph, key: 'before' | 'after'): RtfParagraph =>
	para[key] === undefined ? {} : { [key]: para[key] };
