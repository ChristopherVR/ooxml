// Puts pictures with a blur, sharpening or noise reduction in place of the plain ones. Loaded with
// the first such picture (`picture-filter.ts`).
import {
	getVisioPageLayers,
	type VisioDocument,
	type VisioImage,
	type VisioShape,
} from 'ooxml-core/visio';
import { pictureUrl } from 'ooxml-core/opc';
import { hasVisioPictureFilter, readVisioPictureFilter } from 'ooxml-core/visio/ui';
import { estimatePageSvgBytes, writePageSvg, type SvgExportResult } from './export-svg';
import {
	filterHold,
	findFiltered,
	takeFiltered,
	dropFiltered,
	type FilteredPixels,
	type FilterHold,
	type FilterWork,
} from './picture-filter-store';
import type { RenderResources } from './render-resources';
import { uniqueId } from './render-svg';

export { dropFiltered, filterHold };

const XLINK = 'http://www.w3.org/1999/xlink';
/** What a drawing may hold as one picture (`RASTER_IMAGE_LIMITS`), which the export checks too. */
const MAX_PICTURE_BYTES = 8 * 1024 * 1024;

// A synchronous export can borrow filtered pixels. Its bevel must still make the same decision
// about filters as the live page and an export made before the pixels were ready.
const originals = new WeakMap<VisioShape, VisioShape>();
export const unfilteredShape = (shape: VisioShape): VisioShape => originals.get(shape) ?? shape;

function withPixels(image: VisioImage, pixels: FilteredPixels): VisioImage {
	const { blur: _b, sharpen: _s, denoise: _d, sourceMimeType: _m, ...plain } = image;
	const { smaller: _, ...shown } = pixels;
	return { ...plain, ...shown };
}

/** The filtered picture when it is worked out, held for the page that draws it. */
export function readyPicture(image: VisioImage, hold: FilterHold): VisioImage | undefined {
	const result = findFiltered(image)?.result;
	return result && takeFiltered(image, hold) ? withPixels(image, result) : undefined;
}

/**
 * Works out the pictures `resources` drew plain and shows each when it is ready, in copies of its
 * shape too (a drag preview). `missed` hears when one stays plain.
 */
export async function paintLater(resources: RenderResources, missed: () => void): Promise<void> {
	const nodes = new Map<FilterWork, SVGElement[]>();
	if (resources.disposed) return;
	for (const [image, node] of resources.unpainted) {
		const work = takeFiltered(image, resources.hold!);
		if (!work) missed();
		else if (nodes.has(work)) nodes.get(work)!.push(node);
		else nodes.set(work, [node]);
	}
	await Promise.all(
		[...nodes].map(async ([work, drawn]) => {
			const id = uniqueId('visio-filtered');
			for (const node of drawn) node.dataset.filtered = id;
			const result = await work.done;
			if (resources.disposed) return;
			if (!result) return missed();
			const url = resources.imageUrl(withPixels(work.image, result));
			// Decoded first, so the plain picture shows until the other one can.
			const picture = new Image();
			picture.src = url;
			await picture.decode?.().catch(() => undefined);
			if (resources.disposed) return;
			for (const node of drawn) {
				node.setAttribute('href', url);
				const copies = (node.getRootNode() as ParentNode).querySelectorAll(
					`[data-filtered="${id}"]`,
				);
				for (const copy of copies) copy.setAttribute('href', url);
			}
		}),
	);
}

const encoded = (bytes: Uint8Array) => 4 * Math.ceil(bytes.byteLength / 3);

/**
 * The drawing with the pictures of a page that are worked out already, for an export that cannot
 * wait. `size` is the estimate for the page with the plain pictures. The file stays under `maxBytes`:
 * without room for all of them it has their smaller forms, and those past the limit stay plain.
 */
export function paintedScene(
	model: VisioDocument,
	pageIndex: number,
	size: number,
	maxBytes: number,
): VisioDocument {
	const ready = new Map<VisioImage, FilteredPixels>();
	/** The stored picture of each, and all that is shown of it, `undefined` for the plain one. */
	const stored = new Map<FilteredPixels, Uint8Array>();
	const shown = new Map<Uint8Array, Set<FilteredPixels | undefined>>();
	const layers = new Set(getVisioPageLayers(model, model.pages[pageIndex]!.id));
	const visit = (shapes: readonly VisioShape[]) => {
		for (const { image, children } of shapes) {
			if (image) {
				const result = hasVisioPictureFilter(image) ? findFiltered(image)?.result : undefined;
				if (result) ready.set(image, result);
				if (result) stored.set(result, image.bytes);
				shown.set(image.bytes, (shown.get(image.bytes) ?? new Set()).add(result));
			}
			visit(children);
		}
	};
	for (const layer of layers) visit(layer.shapes);
	/** What the file grows by; endless for more than a drawing may hold as one picture. */
	const growth = (bytes: Uint8Array, plain: Uint8Array) => {
		if (bytes.byteLength > MAX_PICTURE_BYTES) return Infinity;
		const saved = shown.get(plain)!.size === 1 ? encoded(plain) : 0;
		return Math.max(0, encoded(bytes) - saved);
	};
	let room = maxBytes - size;
	const fits =
		[...stored].reduce((sum, [{ bytes }, plain]) => sum + growth(bytes, plain), 0) <= room;
	const taken = new Map<FilteredPixels, FilteredPixels>();
	for (const [result, plain] of stored) {
		const bytes = fits ? result.bytes : (result.smaller ?? result.bytes);
		const more = growth(bytes, plain);
		if (more > room) continue;
		room -= more;
		taken.set(result, { ...result, bytes });
	}
	if (!taken.size) return model;
	const swap = (shape: VisioShape): VisioShape => {
		const result = shape.image && taken.get(ready.get(shape.image)!);
		const copy = {
			...shape,
			...(result && { image: withPixels(shape.image!, result) }),
			children: shape.children.map(swap),
		};
		if (result) originals.set(copy, shape);
		return copy;
	};
	const painted = {
		...model,
		pages: model.pages.map((item) =>
			layers.has(item) ? { ...item, shapes: item.shapes.map(swap) } : item,
		),
	};
	try {
		estimatePageSvgBytes(painted, painted.pages[pageIndex]!, maxBytes);
		return painted;
	} catch {
		return model;
	}
}

function dataBytes(url: string): Uint8Array {
	const text = atob(url.slice(url.indexOf(',') + 1));
	const bytes = new Uint8Array(text.length);
	for (let i = 0; i < text.length; i++) bytes[i] = text.charCodeAt(i);
	return bytes;
}

/**
 * Works out the pictures an exported page left plain and puts them into its parsed SVG, for output
 * that can wait (PDF and PNG). False when one stays plain. `hold` keeps them for the next page.
 */
export async function bakePictureFilters(svg: Element, hold: FilterHold): Promise<boolean> {
	const pictures = svg.querySelectorAll('use[data-picture-filter]');
	const symbols = new Map(
		Array.from(pictures.length ? svg.querySelectorAll('symbol') : [], (node) => [node.id, node]),
	);
	const stored = new Map<Element, Uint8Array>();
	const uses = new Map<FilterWork, Element[]>();
	let all = true;
	for (const picture of pictures) {
		const symbol = symbols.get(picture.getAttributeNS(XLINK, 'href')!.slice(1))!;
		const url = symbol.querySelector('image')!.getAttributeNS(XLINK, 'href')!;
		if (!stored.has(symbol)) stored.set(symbol, dataBytes(url));
		const cells = readVisioPictureFilter(picture.getAttribute('data-picture-filter')!);
		const mimeType = /^data:([^;]+)/.exec(url)![1] as VisioImage['mimeType'];
		const bytes = stored.get(symbol)!;
		const work = takeFiltered({ bytes, mimeType, ...cells }, hold);
		if (!work) all = false;
		else if (uses.has(work)) uses.get(work)!.push(picture);
		else uses.set(work, [picture]);
	}
	for (const [work, drawn] of uses) {
		const result = await work.done;
		if (!result) {
			all = false;
			continue;
		}
		const plain = symbols.get(drawn[0]!.getAttributeNS(XLINK, 'href')!.slice(1))!;
		const symbol = plain.cloneNode(true) as Element;
		symbol.id = uniqueId('visio-export-image');
		symbol
			.querySelector('image')!
			.setAttributeNS(XLINK, 'xlink:href', pictureUrl(result.bytes, result.mimeType, null));
		plain.after(symbol);
		for (const picture of drawn) {
			picture.setAttributeNS(XLINK, 'xlink:href', `#${symbol.id}`);
			picture.removeAttribute('data-picture-filter');
		}
	}
	if (uses.size) {
		const used = new Set<string | undefined>();
		for (const use of svg.querySelectorAll('use'))
			used.add(use.getAttributeNS(XLINK, 'href')?.slice(1));
		for (const symbol of stored.keys()) if (!used.has(symbol.id)) symbol.remove();
	}
	return all;
}

const parsed = (svg: string): Element =>
	new DOMParser().parseFromString(svg, 'image/svg+xml').documentElement;

/** {@link bakePictureFilters} on the text of an exported page. */
export async function bakedSvg(svg: string): Promise<string> {
	const root = parsed(svg);
	const hold = filterHold();
	try {
		await bakePictureFilters(root, hold);
		return new XMLSerializer().serializeToString(root);
	} finally {
		dropFiltered(hold);
	}
}

/** The page as `exportPageSvg` writes it once its pictures are worked out. */
export async function exportPaintedSvg(
	model: VisioDocument,
	pageIndex: number,
): Promise<SvgExportResult> {
	const hold = filterHold();
	try {
		await bakePictureFilters(parsed(writePageSvg(model, pageIndex, {}, 0).svg), hold);
		return writePageSvg(model, pageIndex, {});
	} finally {
		dropFiltered(hold);
	}
}
