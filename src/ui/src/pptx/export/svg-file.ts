/**
 * An SVG slide that leaves the viewer as a file.
 *
 * The core exporter names the bundled symbol face (`OOXML Noto Symbols`) in the text it draws from
 * Wingdings, Symbol and Webdings runs, since it cannot know which fonts the device that opens the
 * file has. A file carries nothing the viewer's page does, so on another machine those characters
 * would fall to whatever font that machine picks. {@link svgFileBlob} embeds the face as an inline
 * `data:` `@font-face` rule when, and only when, the slide names it (about 100 KB; no request is
 * made, see PRIVACY.md), unless the caller turns it off with `embedSymbolFallback: false`. SVG
 * strings, which the print job places in a document that carries the face once, stay as they are.
 */

import { SYMBOL_FALLBACK_FAMILY } from 'ooxml-core/text';

import { SYMBOL_FALLBACK_CSS } from '../../fonts/symbol-fallback-css';

/** What a binding's SVG file functions accept on top of the core's export options. */
export interface SvgFileOptions {
	/** Embed the bundled symbol face when the slide names it. Default `true`. */
	embedSymbolFallback?: boolean | undefined;
}

/** `svg` with the bundled symbol face as an inline rule, when it names the face and lacks the rule. */
export function embedSymbolFallbackFace(svg: string): string {
	if (
		!svg.includes(SYMBOL_FALLBACK_FAMILY) ||
		svg.includes(`font-family: "${SYMBOL_FALLBACK_FAMILY}"`)
	) {
		return svg;
	}
	const open = svg.indexOf('>');
	return open < 0
		? svg
		: `${svg.slice(0, open + 1)}<defs><style>${SYMBOL_FALLBACK_CSS}</style></defs>${svg.slice(open + 1)}`;
}

/** The SVG as a downloadable `image/svg+xml` file, carrying the symbol face it needs. */
export function svgFileBlob(svg: string, options?: SvgFileOptions): Blob {
	return new Blob([options?.embedSymbolFallback === false ? svg : embedSymbolFallbackFace(svg)], {
		type: 'image/svg+xml;charset=utf-8',
	});
}
