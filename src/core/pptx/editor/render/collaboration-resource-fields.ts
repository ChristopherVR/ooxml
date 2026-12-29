/**
 * collaboration-resource-fields.ts: the fields of a shared slide and element that have a rule of
 * their own, which `collaboration-remote-values.ts` checks them by.
 */
import type { ResourceRule } from '../../../opc/safe-resource-url';
import { PICTURE_MAP_ENTRY } from '../../core/utils/resource-fields';

/**
 * Element fields that hold a resource URL, with where each may point. Web URLs are the
 * linked pictures and media a loader keeps when the host allows external content; paths
 * are package parts the loader did not decode.
 */
export const ELEMENT_RESOURCES: Readonly<Record<string, ResourceRule>> = {
	imageData: { kind: 'image', web: true },
	originalPictureData: { kind: 'image' },
	imageSourceData: { kind: 'image' },
	originalPicturePath: { kind: 'image', path: true },
	svgData: { kind: 'image' },
	posterImage: { kind: 'image', web: true, path: true },
	posterFrameData: { kind: 'image', web: true },
	previewImage: { kind: 'image', path: true },
	previewImageData: { kind: 'image' },
	mediaData: { kind: 'media', web: true },
	modelData: { kind: 'model' },
	oleEmbeddedData: { kind: 'file' },
};

/**
 * The same for fields below the top level that have a rule. The pictures of a diagram's data are
 * read from its package and never linked.
 */
export const NESTED_RESOURCES: ReadonlyMap<string, ResourceRule> = new Map([
	[PICTURE_MAP_ENTRY, { kind: 'image' }],
]);

export const SLIDE_RESOURCES: Readonly<Record<string, ResourceRule>> = {
	backgroundImage: { kind: 'image', web: true },
};

/** The fields the nested check leaves to the rules above and to `sanitizeRemoteElements`. */
export const ELEMENT_OWN: ReadonlySet<string> = new Set([
	...Object.keys(ELEMENT_RESOURCES),
	'children',
]);
export const SLIDE_OWN: ReadonlySet<string> = new Set([
	...Object.keys(SLIDE_RESOURCES),
	'elements',
	'notesShapes',
	'customerData',
	'warnings',
]);
