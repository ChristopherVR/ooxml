import type { PdfImageResource } from 'ooxml-core/pdf/write';
import { decodePdfImage } from '../export/pdf-image';
import { TONE_FILTER_PREFIX } from './render-image';

/** The most pixels a page has recoloured, a small picture counted as if it were larger. */
const MAX_PIXELS = 64_000_000;
const LEAST_PIXELS = 100_000;

/** What the filter of `render-image.ts` makes of each channel value from 0 to 255. */
function toneTable(filter: Element): Uint8Array {
	const steps = Array.from(filter.children, (step) => {
		const func = step.children[0]!;
		const value = (name: string) => Number(func.getAttribute(name));
		return func.getAttribute('type') === 'gamma'
			? (v: number) => v ** value('exponent')
			: (v: number) => Math.max(0, Math.min(1, value('slope') * v + value('intercept')));
	});
	return Uint8Array.from({ length: 256 }, (_, i) =>
		steps.reduce((level, step) => Math.round(255 * step(level / 255)), i),
	);
}

const urlId = (value: string | null) => /^url\(#(.+)\)$/.exec(value ?? '')?.[1];
const XLINK = 'http://www.w3.org/1999/xlink';

/**
 * A PDF has no filter for the brightness, contrast and gamma of a picture, so each such picture of
 * an exported page gets its own copy with those colours, added to `images`.
 */
export async function bakePictureTones(
	doc: Document,
	svg: Element,
	images: Map<string, PdfImageResource>,
): Promise<void> {
	const pictures = svg.querySelectorAll(`use[filter^="url(#${TONE_FILTER_PREFIX}"]`);
	if (!pictures.length) return;
	const byId = new Map(
		Array.from(svg.querySelectorAll('filter, symbol'), (node) => [node.id, node]),
	);
	const baked = new Map<string, string | undefined>();
	let pixels = 0;
	for (const picture of pictures) {
		const filter = byId.get(urlId(picture.getAttribute('filter')) ?? '');
		const symbol = byId.get(picture.getAttributeNS(XLINK, 'href')?.slice(1) ?? '');
		const source = symbol?.querySelector('image')?.getAttributeNS(XLINK, 'href');
		if (!filter || !symbol || !source) continue;
		const table = toneTable(filter);
		const key = `${symbol.id} ${table.join()}`;
		if (!baked.has(key)) {
			let href: string | undefined;
			if (pixels < MAX_PIXELS) {
				const image = await decodePdfImage(doc, source, undefined, (rgba) => {
					for (let i = 0; i < rgba.length; i++) if (i % 4 !== 3) rgba[i] = table[rgba[i]!]!;
				});
				if (image) {
					href = `visio-picture-tone:${baked.size}`;
					images.set(href, image);
					pixels += Math.max(LEAST_PIXELS, image.width * image.height);
				}
			}
			baked.set(key, href);
		}
		const href = baked.get(key);
		if (!href) continue;
		picture.setAttributeNS(XLINK, 'xlink:href', href);
		picture.removeAttribute('filter');
	}
}
