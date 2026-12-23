import type { PptxSlide } from 'ooxml-core/pptx';
import { packageFingerprint } from '../../core/utils/package-fingerprint';
import { shareModel } from '../../core/utils/shared-model';
import { PACKAGE_IMAGE_CONTENT_TYPES } from '../../../opc/package-image';
import { mayUseOriginBlobUrl, pictureUrl } from '../../../opc/picture-url';
import { indexZipArchive, inflateZipEntry } from '../../../opc/zip-archive';
import { safeZipPath } from '../../../opc/zip-headers';
import { walkAndPatchElements } from '../loader/element-patch-walker';
import { isLiteralText, isLocalOnlyUrl } from './collaboration-media-token';

const unsafePath = (): never => {
	throw new RangeError('unsafe package path');
};

/**
 * The content type of a safe package part name with a picture extension. Part names compare
 * case-insensitively and pictures may live in any folder, such as `ppt/Media/` or `ppt/images/`.
 */
function pictureType(path: unknown): string | undefined {
	if (typeof path !== 'string' || !path.includes('/')) return;
	try {
		safeZipPath(path, false, unsafePath);
	} catch {
		return;
	}
	const extension = /\.([a-z0-9]+)$/iu.exec(path)?.[1]?.toLowerCase();
	return extension ? PACKAGE_IMAGE_CONTENT_TYPES[extension] : undefined;
}

/** Only package raster parts can stand in for a slide picture or supply a missing local URL. */
function packagePictureType(path: unknown): string | undefined {
	const type = pictureType(path);
	return type && mayUseOriginBlobUrl(type) ? type : undefined;
}

const isPicture = (value: Record<string, unknown>) =>
	value.type === 'picture' || value.type === 'image';

function isPlainObject(value: object): value is Record<string, unknown> {
	const prototype: unknown = Object.getPrototypeOf(value);
	return prototype === Object.prototype || prototype === null;
}

/**
 * Prepare a synchronous seed when each participant already has the PPTX. The presentation
 * supplies unedited pictures and backgrounds by path, including a layout or master picture that
 * many slides show. A path is trusted only on an object whose `packageFingerprint` names `file`,
 * so pictures from another deck carry their own data. Every inline picture is charged to
 * `budget`. Preserve other media inline or decline the entire seed: a disposable document
 * cannot finish an asynchronous media upload after it is encoded.
 */
export function preparePackageSlides(
	slides: PptxSlide[],
	file: Uint8Array | undefined,
	budget: number,
): PptxSlide[] | 'unsupported-media' | 'size-limit' {
	let archive: ReturnType<typeof indexZipArchive> | undefined;
	let fingerprint: string | undefined;
	let failure: 'unsupported-media' | 'size-limit' | undefined;
	const images = new Map<string, string>();
	const part = (path: unknown, type = packagePictureType(path)) => {
		if (!file || !type) return undefined;
		archive ??= indexZipArchive(file);
		return archive?.entries.get(path as string);
	};
	// The part `owner[field]` names, when a load of `file` put that path there.
	const loadedPart = (owner: object, field: string, type?: string) => {
		const record = owner as Record<string, unknown>;
		const entry = part(record[field], type ?? packagePictureType(record[field]));
		if (!entry || !archive) return undefined;
		fingerprint ??= packageFingerprint(archive);
		return record.packageFingerprint === fingerprint ? entry : undefined;
	};
	// Every inline copy is written to the room, so each one is charged.
	const charge = (length: number) => {
		budget -= length;
		if (budget < 0) failure = 'size-limit';
		return !failure;
	};
	const inline = (path: unknown) => {
		const entry = part(path);
		const type = packagePictureType(path);
		if (!entry || !type) {
			failure = 'unsupported-media';
			return undefined;
		}
		if (!charge(4 * Math.ceil(entry.uncompressedSize / 3) + type.length + 'data:;base64,'.length))
			return undefined;
		const url =
			images.get(entry.name) ?? pictureUrl(inflateZipEntry(entry, { verifyCrc: true }), type, null);
		images.set(entry.name, url);
		return url;
	};
	const text = (value: string, key: string, owner?: Record<string, unknown>) => {
		if (isLiteralText(key)) return value;
		// The package supplies a loaded, unedited picture by path, so its local or inline copy is left out.
		if (
			owner &&
			isPicture(owner) &&
			key === 'imageData' &&
			!owner.imageDataEdited &&
			loadedPart(owner, 'imagePath') &&
			(value.startsWith('data:image/') || isLocalOnlyUrl(value))
		)
			return undefined;
		if (value.startsWith('data:')) return charge(value.length) ? value : undefined;
		if (!isLocalOnlyUrl(value)) return value;
		// Unknown local URLs (including picture bullets) must not depend on a later upload.
		if (owner?.imageDataEdited || !key.endsWith('Data')) {
			failure = 'unsupported-media';
			return undefined;
		}
		// Only a path loaded beside this URL names the same picture in this package.
		const path = key.slice(0, -4) + 'Path';
		return inline(owner && loadedPart(owner, path) && owner[path]);
	};
	// Copy plain objects and arrays. Binary fields such as an embedded workbook keep their typed
	// value: hosts may save the prepared slides before the document has synchronised.
	const copies = new WeakMap<object, unknown>();
	const copy = (value: unknown, key: string, owner?: Record<string, unknown>): unknown => {
		if (failure) return undefined;
		if (typeof value === 'string') return text(value, key, owner);
		if (value === null || typeof value !== 'object') return value;
		if (copies.has(value)) return copies.get(value);
		if (Array.isArray(value)) {
			const items: unknown[] = [];
			copies.set(value, items);
			for (const [index, item] of value.entries()) items.push(copy(item, String(index)));
			return items;
		}
		if (!isPlainObject(value)) return value;
		// Lazy loads have a path but no imageData. Any other path may name a different picture
		// in this package, so that picture needs its own data.
		if (
			isPicture(value) &&
			value.imagePath &&
			!value.imageDataEdited &&
			!value.imageData &&
			!loadedPart(value, 'imagePath')
		)
			failure = 'unsupported-media';
		const result: Record<string, unknown> = {};
		copies.set(value, result);
		for (const [field, child] of Object.entries(value)) {
			const next = copy(child, field, value);
			if (next !== undefined) result[field] = next;
		}
		return result;
	};
	const prepared: PptxSlide[] = [];
	for (const slide of slides) {
		const { backgroundImage, ...rest } = slide;
		delete rest.backgroundImagePath;
		const result = copy(rest, '') as PptxSlide | undefined;
		if (!result) break;
		// Peers resolve a loaded background in any picture format from their own package, so an
		// inherited layout or master picture is never inlined per slide.
		const path = slide.backgroundImagePath;
		if (loadedPart(slide, 'backgroundImagePath', pictureType(path)))
			result.backgroundImagePath = path;
		else if (isLocalOnlyUrl(backgroundImage)) failure = 'unsupported-media';
		// An inline or linked picture is not the loaded part, whatever path is left over.
		else if (backgroundImage !== undefined)
			result.backgroundImage = text(backgroundImage, 'backgroundImage');
		prepared.push(result);
	}
	if (failure) return failure;
	// Use the shared writer's existing part binding even when saving the seed before Yjs sync.
	return archive ? prepared.map((slide) => shareModel(slide)) : prepared;
}

/** Build a display-only copy for a host with the backing package. Resolve missing paths with
 * the same handler's getImageData, cache misses as undefined and call again with the results.
 * Scope the cache to one load. Never reconcile the returned display copies into the document.
 * Only a picture the room left out is shown from its path: a media token is the picture's own
 * upload, which may not be the part of that name in this package.
 */
export function packagePictureView(
	slides: PptxSlide[],
	urls?: ReadonlyMap<string, string | undefined>,
) {
	const missing = new Set<string>();
	const resolve = (
		path: string | undefined,
		value: string | undefined,
		type: typeof pictureType,
	) => {
		if (value || !path || !type(path)) {
			return value;
		}
		if (!urls?.has(path)) {
			missing.add(path);
		}
		return urls?.get(path) ?? value;
	};
	const project = (items: PptxSlide['elements']) =>
		walkAndPatchElements(items, (el) => {
			if ((el.type !== 'picture' && el.type !== 'image') || el.imageDataEdited) {
				return el;
			}
			const imageData = resolve(el.imagePath, el.imageData, packagePictureType);
			return imageData === el.imageData ? el : { ...el, imageData };
		});
	const display = slides.map((slide) => {
		const elements = project(slide.elements);
		const notesShapes = slide.notesShapes && project(slide.notesShapes);
		const backgroundImage = resolve(slide.backgroundImagePath, slide.backgroundImage, pictureType);
		return elements === slide.elements &&
			notesShapes === slide.notesShapes &&
			backgroundImage === slide.backgroundImage
			? slide
			: { ...slide, elements, notesShapes, backgroundImage };
	});
	return { display, missing };
}

/**
 * A package-backed room's seed and display resources, scoped to one loaded package.
 * `project` reads only already cached results; use `resolveDisplay` or `bindDisplay` to load parts.
 */
export function createPackageCollaboration(
	file: Uint8Array,
	loadImage: (path: string) => Promise<string | undefined>,
) {
	return {
		/** Prepare an empty room's seed. Check the encoded room size separately. */
		prepareSeed: (slides: PptxSlide[], budget: number) =>
			preparePackageSlides(slides, file, budget),
		...createPackagePictureDisplay(loadImage),
	};
}

/**
 * Display-only projection over one already-opened backing presentation. Keep the
 * unprojected slides for editing, reconciliation and saving. No transport or raw
 * package bytes are needed to draw a room that has already been seeded.
 * Exported for the separately shipped UI's adapter.
 * @internal
 */
export function createPackagePictureDisplay(
	loadImage: (path: string) => Promise<string | undefined>,
) {
	const { project, resolveDisplay } = createPackagePictureView(loadImage);
	return {
		/** Draw using parts already available in this package's display cache. */
		project,
		resolveDisplay,
		/** Keep one surface current across overlapping resolves. Dispose it on unmount or reload. */
		bindDisplay(apply: (slides: PptxSlide[]) => void) {
			let version = 0;
			let disposed = false;
			return {
				async show(slides: PptxSlide[]): Promise<void> {
					if (disposed) return;
					const request = ++version;
					const display = await resolveDisplay(slides);
					if (!disposed && request === version) apply(display);
				},
				dispose() {
					disposed = true;
				},
			};
		},
	};
}

function createPackagePictureView(loadImage: (path: string) => Promise<string | undefined>) {
	const urls = new Map<string, string | undefined>();
	const pending = new Map<string, Promise<void>>();
	const load = (path: string): Promise<void> => {
		const existing = pending.get(path);
		if (existing) return existing;
		const request = Promise.resolve()
			.then(() => loadImage(path))
			.then(
				(url) => urls.set(path, url),
				() => urls.set(path, undefined),
			)
			.then(() => {
				pending.delete(path);
			});
		pending.set(path, request);
		return request;
	};
	const project = (slides: PptxSlide[]): PptxSlide[] => {
		const { display } = packagePictureView(slides, urls);
		return display.some((slide, i) => slide !== slides[i]) ? display : slides;
	};
	return {
		project,
		async resolveDisplay(slides: PptxSlide[]) {
			const { display, missing } = packagePictureView(slides, urls);
			if (missing.size === 0) {
				return display.some((slide, i) => slide !== slides[i]) ? display : slides;
			}
			await Promise.all([...missing].map(load));
			return project(slides);
		},
	};
}
