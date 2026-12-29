import type { PdfImageResource } from 'ooxml-core/pdf/write';
import { decodePdfImage } from '../export/pdf-image';
import { TONE_FILTER } from './render-image';

/** The most pixels a page has recoloured, a small picture counted as if it were larger. */
const MAX_PIXELS = 64_000_000;
const LEAST_PIXELS = 100_000;

/** The component transfers that render-image.ts puts on each channel, in order. */
type Step = [exponent: number] | [slope: number, intercept: number];
function transfers(filter: Element, channel: number): Step[] {
	return Array.from(filter.children, (step): Step => {
		const func = step.children[channel]!;
		const value = (name: string) => Number(func.getAttribute(name));
		return func.getAttribute('type') === 'gamma'
			? [value('exponent')]
			: [value('slope'), value('intercept')];
	});
}

function toneTable(steps: Step[]): Uint8Array {
	return Uint8Array.from({ length: 256 }, (_, i) =>
		steps.reduce((level, [factor, offset]) => {
			const v = level / 255;
			return Math.round(
				255 * (offset === undefined ? v ** factor : Math.max(0, Math.min(1, factor * v + offset))),
			);
		}, i),
	);
}

const urlId = (value: string | null) => /^url\(#(.+)\)$/.exec(value ?? '')?.[1];
const XLINK = 'http://www.w3.org/1999/xlink';

/**
 * A PDF has no filter for the light, brightness, contrast and gamma of a picture, so each such picture of
 * an exported page gets its own copy with those colours, added to `images`.
 */
export async function bakePictureTones(
	doc: Document,
	svg: Element,
	images: Map<string, PdfImageResource>,
): Promise<void> {
	const pictures = svg.querySelectorAll(`use[filter^="url(#${TONE_FILTER}-"]`);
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
		// A coloured light changes each channel differently.
		const channels = [0, 1, 2].map((channel) => transfers(filter, channel));
		const key = `${symbol.id} ${JSON.stringify(channels)}`;
		if (!baked.has(key)) {
			let href: string | undefined;
			if (pixels < MAX_PIXELS) {
				const tables = channels.map(toneTable);
				const image = await decodePdfImage(doc, source, undefined, (rgba) => {
					for (let i = 0; i < rgba.length; i += 4)
						for (let c = 0; c < 3; c++) rgba[i + c] = tables[c]![rgba[i + c]!]!;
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
