/**
 * Pure SVG-print string helpers, shared by bindings that offer a vector print
 * path (currently React). These build self-contained SVG / print-HTML strings
 * and escape text; they touch no DOM.
 *
 * The DOM-bound driver pieces (cloning the live element tree, reading
 * `getComputedStyle`, fetching images to base64, `Blob` wrapping) stay in the
 * binding; only the string assembly and escaping live here.
 */
import { sanitizeMarkupOrEmpty } from '../render/dompurify-safe';

/* ------------------------------------------------------------------ */
/*  Types                                                              */
/* ------------------------------------------------------------------ */

/** Options for SVG print serialization. */
export interface SvgPrintOptions {
	/** Slide width in pixels. */
	width: number;
	/** Slide height in pixels. */
	height: number;
	/** Optional background colour for the slide. */
	backgroundColor?: string;
	/** Whether to inline all computed styles. Default: true. */
	inlineStyles?: boolean;
	/** Whether to embed external images as base64. Default: true. */
	embedImages?: boolean;
	/** Custom CSS to inject into the SVG. */
	customCss?: string;
}

/** Result of serializing a slide to SVG for printing. */
export interface SvgPrintResult {
	/** The complete SVG XML string. */
	svg: string;
	/** The width of the SVG in pixels. */
	width: number;
	/** The height of the SVG in pixels. */
	height: number;
}

/** Options for {@link buildPrintDocument}. */
export interface PrintDocumentOptions {
	title?: string;
	orientation?: 'landscape' | 'portrait';
	colorFilter?: string;
	/**
	 * PowerPoint's Print > "Scale to Fit Paper". Defaults to `true` (the only
	 * behavior this vector print path ever had before this option existed):
	 * each slide's SVG shrinks/grows to fill its page while preserving aspect
	 * ratio. `false` renders each SVG at its native `width`/`height` (px)
	 * instead, which may overflow or under-fill the page.
	 */
	scaleToFit?: boolean;
	/**
	 * `@font-face` rules for the printed document, which cannot see the page's fonts.
	 * The print stylesheet encodes `<` as a CSS escape before embedding these rules.
	 */
	fontFaceCss?: string;
}

/* ------------------------------------------------------------------ */
/*  XML escaping                                                       */
/* ------------------------------------------------------------------ */

/** Characters that need escaping in XML attribute values. */
const XML_ESCAPE_MAP: Record<string, string> = {
	'&': '&amp;',
	'<': '&lt;',
	'>': '&gt;',
	'"': '&quot;',
	"'": '&apos;',
};

/** Escape a string for safe inclusion in XML/SVG content. */
export function escapeXml(text: string): string {
	return text.replace(/[&<>"']/gu, (ch) => XML_ESCAPE_MAP[ch] || ch);
}

/* ------------------------------------------------------------------ */
/*  Non-text interpolation guards                                      */
/* ------------------------------------------------------------------ */

/**
 * Characters permitted in a caller-supplied CSS declaration (e.g. a
 * `filter: ...;` rule) that gets interpolated, unescaped, into a `<style>`
 * element. HTML-escaping isn't an option here since the value must remain
 * valid CSS, so instead this is a strict allow-list: letters, digits,
 * whitespace, and common declaration punctuation. Deliberately excludes
 * `<`, `>`, `/`, quotes, and `{`/`}`, so nothing in this set can close the
 * surrounding `<style>` tag or smuggle in a sibling element.
 */
const SAFE_CSS_DECLARATION = /^[a-zA-Z0-9\s():;,.%-]*$/u;

/**
 * Sanitize a caller-supplied CSS declaration before it is embedded into the
 * print stylesheet. Callers of this library only ever pass a handful of
 * known-literal `filter:` values, but this function is a public export, so
 * it cannot assume that holds; anything outside the safe character set
 * (e.g. an attempt to close the `<style>` tag) is dropped rather than
 * embedded.
 */
export function sanitizeCssDeclaration(value: string): string {
	return SAFE_CSS_DECLARATION.test(value) ? value : '';
}

/**
 * Coerce a caller-supplied orientation to one of the two literal values it
 * is typed as. `PrintDocumentOptions.orientation` is typed as a union at
 * compile time, but this function is a public export reachable from plain
 * JS callers, so a runtime check keeps the value that reaches `@page` /
 * `<style>` interpolation confined to those two known-safe strings.
 */
export function sanitizeOrientation(value: 'landscape' | 'portrait'): 'landscape' | 'portrait' {
	return value === 'portrait' ? 'portrait' : 'landscape';
}

/** Element/attribute shapes that are never legitimate in a rendered slide SVG. */
const UNSAFE_SVG_SUBSTRINGS = [
	'</section',
	'<script',
	'<foreignobject',
	'<iframe',
	'<embed',
	'<object',
	'<feimage',
	// eslint-disable-next-line no-script-url -- security deny-list entry: verifies the scheme is rejected, never executed.
	'javascript:',
];

/** Matches an `on<event>=` handler attribute, e.g. `onload=`, `onclick=`. */
const EVENT_HANDLER_ATTR_RE = /\son\w+\s*=/iu;

const TAG_RE = /<[^<>]*>/gu;
const QUOTED_VALUE_RE = /"[^"]*"|'[^']*'/gu;

/**
 * The part of the markup the deny-list looks at: its tags. The words of a slide may well say
 * "javascript:" or "onclick =". Markup with a `<` or `>` outside a tag is not split, but searched
 * whole.
 */
function taggedMarkup(svg: string): string {
	// oxlint-disable-next-line security/no-regex-markup-removal -- what is left is only searched for a stray bracket, never used
	return /[<>]/u.test(svg.replace(TAG_RE, '')) ? svg : (svg.match(TAG_RE) ?? []).join('\n');
}

/** The markup with each quoted attribute value blanked; unchanged when its quotes do not pair up. */
function withoutValues(markup: string): string {
	return markup.replace(TAG_RE, (tag) => {
		const bare = tag.replace(QUOTED_VALUE_RE, ' ');
		return /["']/u.test(bare) ? tag : bare;
	});
}

const USE_RE = /<use\b/giu;
const CLEAN_USE_RE = /<use\b(?:[^"'<>]|"[^"<>]*"|'[^'<>]*')*>/giu;

/**
 * Whether a `<use>` names anything but an object of its own document, or cannot be split into its
 * attributes with certainty. {@link sanitizeSlideSvg} asks the parser as well.
 */
function usesForeignObject(markup: string): boolean {
	const tags = markup.match(CLEAN_USE_RE) ?? [];
	return (
		tags.length !== (markup.match(USE_RE) ?? []).length ||
		tags.some((tag) => /href\s*=(?!\s*["']#)/iu.test(tag))
	);
}

/**
 * Guard against a malformed or tampered per-slide SVG string breaking out
 * of the `<section>` wrapper it's embedded in (unescaped) by
 * {@link buildPrintDocument}.
 *
 * This is deliberately an allow-list first, deny-list second check, not
 * just a deny-list: legitimate SVG produced by this library's own
 * `SvgExporter` render path is always a single well-formed `<svg>...</svg>`
 * root element, so anything that doesn't structurally look like that is
 * rejected outright. The deny-list then additionally screens for common
 * SVG-based script-injection vectors (`<script>`, `<foreignObject>` (which
 * can embed arbitrary HTML), `on*=` event handler attributes, `javascript:`
 * URIs, `<use>` of another document) so a crafted-but-still-`<svg>...</svg>`-shaped payload is also
 * rejected.
 */
export function isSafeSvgMarkup(svg: string): boolean {
	const trimmed = svg.trim();
	if (!trimmed.toLowerCase().startsWith('<svg') || !trimmed.toLowerCase().endsWith('</svg>')) {
		return false;
	}

	const markup = taggedMarkup(trimmed);
	const lower = markup.toLowerCase();
	if (UNSAFE_SVG_SUBSTRINGS.some((needle) => lower.includes(needle))) {
		return false;
	}

	return !EVENT_HANDLER_ATTR_RE.test(withoutValues(markup)) && !usesForeignObject(markup);
}

/**
 * Coerce a caller-supplied pixel dimension to a positive finite number before
 * it is interpolated into markup or a stylesheet. The parameters are typed as
 * `number`, but these functions are public exports reachable from plain JS,
 * so a string smuggled in as a "width" must not be able to close a `<style>`
 * or an attribute. Anything unusable becomes `1`.
 */
export function sanitizePixelDimension(value: number): number {
	const numeric = typeof value === 'number' ? value : Number(value);
	return Number.isFinite(numeric) && numeric > 0 ? numeric : 1;
}

/** Slide markup that went through {@link sanitizeSlideSvg}. */
export type SafeSlideSvg = string & { readonly safeSlideSvg: true };

/**
 * The markup of one slide, safe to place in a print document, or `undefined` when it is refused:
 * the caller then prints the slide some other way instead of an empty page.
 */
export function sanitizeSlideSvg(
	svg: string,
	width: number,
	height: number,
): SafeSlideSvg | undefined {
	if (!isSafeSvgMarkup(svg)) {
		return undefined;
	}
	let foreign = false;
	const sanitized = sanitizeMarkupOrEmpty(
		svg,
		{
			USE_PROFILES: { svg: true, svgFilters: true },
			// Warped text and tiled backgrounds repeat an object of the slide.
			ADD_TAGS: ['use'],
		},
		(node, attribute) => {
			if (attribute.attrName !== 'href' && attribute.attrName !== 'xlink:href') return;
			const name = node.nodeName.toLowerCase();
			if ((name === 'use' || name === 'feimage') && !attribute.attrValue.startsWith('#'))
				foreign = true;
			// A picture this page holds in memory, which a document it opens can read too.
			if (name === 'image' && attribute.attrValue.startsWith('blob:'))
				attribute.forceKeepAttr = true;
		},
	).trim();
	if (!sanitized || foreign) {
		return undefined;
	}
	if (sanitized.toLowerCase().startsWith('<svg')) {
		return sanitized as SafeSlideSvg;
	}
	const safeWidth = sanitizePixelDimension(width);
	const safeHeight = sanitizePixelDimension(height);
	return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${safeWidth} ${safeHeight}" width="${safeWidth}" height="${safeHeight}">${sanitized}</svg>` as SafeSlideSvg;
}

/* ------------------------------------------------------------------ */
/*  Print stylesheet / document construction                           */
/* ------------------------------------------------------------------ */

/**
 * Build print-ready CSS rules to inject into the SVG foreignObject. These
 * override browser defaults and ensure clean print output.
 */
export function buildPrintStyleSheet(width: number, height: number, customCss?: string): string {
	const safeWidth = sanitizePixelDimension(width);
	const safeHeight = sanitizePixelDimension(height);
	return `
    * { box-sizing: border-box; margin: 0; padding: 0; }
    :host, :root {
      width: ${safeWidth}px;
      height: ${safeHeight}px;
      overflow: hidden;
    }
    img { display: block; max-width: 100%; }
    /* Force backgrounds to print */
    * {
      -webkit-print-color-adjust: exact !important;
      print-color-adjust: exact !important;
    }
    /* Remove scrollbars */
    *::-webkit-scrollbar { display: none !important; }
    * { scrollbar-width: none !important; }
    /* Remove interactive-only elements */
    [data-export-ignore="true"] { display: none !important; }
    ${customCss || ''}
  `.trim();
}

/**
 * Generate a multi-page HTML document embedding all per-slide SVG strings,
 * suitable for print-to-PDF conversion. Each slide is placed in its own page
 * section with a page-break marker.
 *
 * @param svgs Array of per-slide SVG strings.
 * @param width Slide width in pixels.
 * @param height Slide height in pixels.
 */
export function buildPrintDocument(
	svgs: string[],
	width: number,
	height: number,
	options: PrintDocumentOptions = {},
): string {
	// The structural guard runs first, then DOMPurify rewrites the markup, before it is spliced in.
	const pages = svgs.map((svg) => sanitizeSlideSvg(svg, width, height) ?? '');
	return assemblePrintDocument(pages as SafeSlideSvg[], width, height, options);
}

/** {@link buildPrintDocument} for pages that are sanitized already. */
export function assemblePrintDocument(
	pages: readonly SafeSlideSvg[],
	width: number,
	height: number,
	options: PrintDocumentOptions = {},
): string {
	const {
		title = 'Print',
		orientation = 'landscape',
		colorFilter = '',
		scaleToFit = true,
		fontFaceCss = '',
	} = options;
	// HTML reads <style> as raw text. A CSS escape keeps a literal '<' out of that HTML.
	const safeFontFaceCss =
		typeof fontFaceCss === 'string' ? fontFaceCss.replace(/</gu, '\\3c ') : '';
	const safeOrientation = sanitizeOrientation(orientation);
	const safeColorFilter = sanitizeCssDeclaration(colorFilter);
	const safeWidth = sanitizePixelDimension(width);
	const safeHeight = sanitizePixelDimension(height);
	// Options > Advanced > "Print scale to fit" off: render each slide SVG at
	// its native `width`/`height` instead of shrinking/growing it to fill the
	// page, matching PowerPoint's "Scale to Fit Paper" off.
	const svgSizeStyle = scaleToFit
		? '.print-slide-page svg { max-width: 100%; max-height: 100%; width: auto; height: auto; }'
		: `.print-slide-page svg { max-width: none; max-height: none; width: ${safeWidth}px; height: ${safeHeight}px; }`;

	const slidePages = pages
		.map(
			(page, i) => `<section class="print-slide-page" aria-label="Slide ${i + 1}">
  ${page}
</section>`,
		)
		.join('\n');

	return `<!doctype html>
<html>
<head>
  <meta charset="utf-8" />
  <title>${escapeXml(title)}</title>
  <style>
    :root { color-scheme: light; forced-color-adjust: none; }
    * { box-sizing: border-box; margin: 0; padding: 0; }
    body {
      background: #fff;
      ${safeColorFilter}
    }
    .print-slide-page {
      page-break-after: always;
      display: flex;
      align-items: center;
      justify-content: center;
      width: 100vw;
      height: 100vh;
      padding: 5mm;
    }
    .print-slide-page:last-child {
      page-break-after: auto;
    }
    ${svgSizeStyle}
    ${safeFontFaceCss}
    @page {
      size: ${safeOrientation};
      margin: 5mm;
    }
    @media print {
      body {
        -webkit-print-color-adjust: exact;
        print-color-adjust: exact;
      }
    }
    @media screen {
      body {
        background: #e5e7eb;
        display: flex;
        flex-direction: column;
        align-items: center;
        gap: 16px;
        padding: 16px;
      }
      .print-slide-page {
        background: #fff;
        box-shadow: 0 2px 8px rgba(0,0,0,0.15);
        border-radius: 4px;
        page-break-after: auto;
        width: ${safeOrientation === 'landscape' ? '297mm' : '210mm'};
        height: ${safeOrientation === 'landscape' ? '210mm' : '297mm'};
      }
    }
  </style>
</head>
<body>
  ${slidePages}
</body>
</html>`;
}

/** Convert an SVG string to a data URL. */
export function svgToDataUrl(svg: string): string {
	const encoded = encodeURIComponent(svg);
	return `data:image/svg+xml;charset=utf-8,${encoded}`;
}
