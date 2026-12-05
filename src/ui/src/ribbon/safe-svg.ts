/**
 * Turns an SVG string into a node without going through `innerHTML`. Moved from pptx-viewer
 * (`packages/shared/src/web-components/safe-svg.ts`).
 *
 * Gallery previews come from trusted geometry and escaped theme data, but a string-to-HTML sink
 * is exactly what static analysis (and a future careless caller) cannot prove safe. Parsing as an
 * SVG *document* never runs script, and anything executable (`<script>`, `<foreignObject>`,
 * embeds, event-handler attributes, `javascript:` URLs) is stripped as defence in depth. Returns
 * `null` for anything that is not a well-formed `<svg>` root.
 */
const BLOCKED_ELEMENTS = new Set(['script', 'foreignobject', 'iframe', 'object', 'embed']);

/**
 * An event handler, or a URL a browser would run as script: `javascript:` and `vbscript:` (even
 * with whitespace or control characters inside the scheme, which browsers skip) and `data:` other
 * than a picture.
 */
function isUnsafeAttribute(attribute: Attr): boolean {
	if (/^on/iu.test(attribute.name)) return true;
	const value = attribute.value.replace(/[\u0000-\u0020\u007f-\u009f\u200b-\u200d\ufeff]/gu, '');
	return /^(?:javascript|vbscript):/iu.test(value) || /^data:(?!image\/)/iu.test(value);
}

export function parseSvgPreview(doc: Document, svg: string): Element | null {
	const Parser = doc.defaultView?.DOMParser ?? globalThis.DOMParser;
	if (typeof Parser !== 'function') return null;
	const parsed = new Parser().parseFromString(svg, 'image/svg+xml');
	const root = parsed.documentElement;
	if (root.localName !== 'svg' || parsed.getElementsByTagName('parsererror').length > 0)
		return null;
	for (const node of Array.from(root.querySelectorAll('*'))) {
		if (BLOCKED_ELEMENTS.has(node.localName.toLowerCase())) {
			node.remove();
			continue;
		}
		for (const attribute of Array.from(node.attributes))
			if (isUnsafeAttribute(attribute)) node.removeAttribute(attribute.name);
	}
	for (const attribute of Array.from(root.attributes))
		if (isUnsafeAttribute(attribute)) root.removeAttribute(attribute.name);
	return doc.importNode(root, true);
}
