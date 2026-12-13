/**
 * Which deck resource URLs a surface may hand to an element that loads them: a picture's
 * `<img src>`, a clip's `<video>`/`<audio>`/`<source src>` and poster, a caption `<track src>`.
 *
 * Every binding draws these fields straight from the model, and the model is whatever the deck,
 * a JSON import or a collaborator put there. A surface only ever needs three kinds of address:
 *
 * - a `data:` URL whose own type is one the element shows (`image/*` for a picture, audio,
 *   video or a picture for a clip, WebVTT or plain text for captions);
 * - a `blob:` URL, which only the page itself can make;
 * - an `http(s)` address, a linked picture or clip that `linkedContentView` has already let
 *   through for this viewer.
 *
 * Anything else (`javascript:` and the other script schemes, disguised schemes, `data:` URLs of
 * another type, scheme-relative `//host` addresses that would skip the linked-content consent,
 * package paths that do not name a fetchable resource) is never handed to the browser.
 *
 * Each check takes the one value it vouches for, so a caller guards the exact value it renders:
 * `if (isSafeImageSrc(src)) <img src={src}>`.
 */
import { isAllowedResourceUrl, parseDataUrlHeader } from 'ooxml-core/opc';
import type { MediaPptxElement, Model3DPptxElement } from 'ooxml-core/pptx';

// Object URLs carry the page's own origin and a UUID; nothing in them needs a space or control.
const OBJECT_URL = new RegExp('^blob:[^\\s\\u0000-\\u001f\\u007f]+$', 'u');
const CAPTION_TYPES: ReadonlySet<string> = new Set(['text/vtt', 'text/plain']);

const isObjectUrl = (value: string): boolean => OBJECT_URL.test(value);

/** Whether `src` may be the source of a picture (`<img>`, an SVG `<image>`, a poster). */
export function isSafeImageSrc(src: unknown): src is string {
	if (typeof src !== 'string') return false;
	return isObjectUrl(src) || isAllowedResourceUrl(src, { kind: 'image', web: true });
}

/** Whether `src` may be the source of a clip (`<video>`, `<audio>`, `<source>`). */
export function isSafeMediaSrc(src: unknown): src is string {
	if (typeof src !== 'string') return false;
	return isObjectUrl(src) || isAllowedResourceUrl(src, { kind: 'media', web: true });
}

/** A recovered OLE attachment is inline file data, not a link to another resource. */
export function embeddedOleDataUrl(src: unknown): string | undefined {
	return typeof src === 'string' && parseDataUrlHeader(src) ? src : undefined;
}

/** Whether `src` may be the source of a caption `<track>`. */
export function isSafeCaptionSrc(src: unknown): src is string {
	if (typeof src !== 'string') return false;
	if (isObjectUrl(src)) return true;
	const header = parseDataUrlHeader(src);
	if (header) return CAPTION_TYPES.has(header.mime);
	return isAllowedResourceUrl(src, { kind: 'file', web: true });
}

/** `src` when {@link isSafeImageSrc} allows it, otherwise `undefined`. */
export function safeImageSrc(src: string | null | undefined): string | undefined {
	return isSafeImageSrc(src) ? src : undefined;
}

/** `src` when {@link isSafeMediaSrc} allows it, otherwise `undefined`. */
export function safeMediaSrc(src: string | null | undefined): string | undefined {
	return isSafeMediaSrc(src) ? src : undefined;
}

/**
 * The source of a caption track: its `src` when {@link isSafeCaptionSrc} allows it, otherwise
 * its inline WebVTT `content` as a `data:` URL, otherwise `undefined`.
 */
export function captionTrackSrc(track: {
	readonly src?: string | undefined;
	readonly content?: string | undefined;
}): string | undefined {
	if (isSafeCaptionSrc(track.src)) return track.src;
	return track.content
		? `data:text/vtt;charset=utf-8,${encodeURIComponent(track.content)}`
		: undefined;
}

/**
 * The playable source of a media element: its inline `mediaData`, otherwise its `mediaPath`
 * resolved through the viewer's media URLs, each only when {@link isSafeMediaSrc} allows it.
 */
export function mediaElementSrc(
	element: Pick<MediaPptxElement, 'mediaData' | 'mediaPath'>,
	mediaDataUrls: ReadonlyMap<string, string>,
): string | undefined {
	return (
		safeMediaSrc(element.mediaData) ??
		safeMediaSrc(element.mediaPath ? mediaDataUrls.get(element.mediaPath) : undefined)
	);
}

/** The poster of a 3D model: its `posterImage` over its `imageData`, each only when safe. */
export function model3dPosterSrc(
	element: Pick<Model3DPptxElement, 'posterImage' | 'imageData'>,
): string | undefined {
	return safeImageSrc(element.posterImage) ?? safeImageSrc(element.imageData);
}
