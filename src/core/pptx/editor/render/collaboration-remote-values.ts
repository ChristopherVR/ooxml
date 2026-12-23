/**
 * collaboration-remote-values.ts: what a collaboration peer may put into the deck.
 *
 * Everything read back from the shared Y.Doc was written by some peer, and a peer can write
 * anything the CRDT can carry. Before a slide read from the document reaches a binding (and
 * through it the DOM, a download or a new browser tab), every element id is put in the safe
 * token form the loader builds ids in, and every resource URL and MIME type is checked
 * against the rule of its field, inside tables, fills and text too
 * (`collaboration-remote-nested.ts`). A box is drawn from finite numbers only. A value that
 * fails is left out and reported as a `COLLABORATION_REMOTE_VALUE_REJECTED` warning on its
 * slide, which the bindings show.
 *
 * Those warnings describe this client's view only, so they never travel back into the
 * shared document (see {@link sharedSlideRecord}).
 */

import type { PptxCompatibilityWarning, PptxElement, PptxSlide } from 'ooxml-core/pptx';

import { MAX_PICTURE_EDIT_BYTES } from '../../core/utils/picture-raster-header';
import { isCustomerDataType, isOwnPartPlace } from '../../core/utils/own-part';
import { withFiniteGeometry } from '../../core/utils/number-fields';
import { hasOnlyXmlNames } from '../../core/utils/raw-markup-names';
import { REMOTE_VALUE_REJECTED } from '../../core/utils/remote-value-code';
import { shareModel } from '../../core/utils/shared-model';
import { safeIdToken } from '../../../opc/part-name';
import {
	isAllowedResourceUrl,
	isWellFormedContentType,
	normalizeMimeType,
	parseDataUrlHeader,
	type ResourceRule,
} from '../../../opc/safe-resource-url';
import type { CollaborationMedia } from './collaboration-media';
import { dropInvalidNested, takeFields } from './collaboration-remote-nested';

export { REMOTE_VALUE_REJECTED };

/** Warning code for a picture or media file a peer could not share because it is too large. */
export const REMOTE_MEDIA_WITHHELD = 'COLLABORATION_MEDIA_WITHHELD';

/** Warning code for a file kept in the host's storage that this participant could not read. */
export const REMOTE_MEDIA_UNREADABLE = 'COLLABORATION_MEDIA_UNREADABLE';

/** Warning code for a change that a collaborator's change to the same item left no place for. */
export const REMOTE_EDIT_DROPPED = 'COLLABORATION_EDIT_DROPPED';

/**
 * The notice for it, without an element for the slide's own notes and comments. `notice` tells it
 * from the next one for the same item.
 */
export const droppedEditWarning = (
	slideId: string,
	elementId: string | undefined,
	notice: string,
): PptxCompatibilityWarning => ({
	code: REMOTE_EDIT_DROPPED,
	message: `A change was not kept (${notice}).`,
	severity: 'warning',
	scope: elementId === undefined ? 'slide' : 'element',
	slideId,
	...(elementId !== undefined && { elementId }),
});

/** One value a peer sent that was left out of this client's deck. */
export interface RemoteValueRejection {
	/** The element it belonged to; absent when the element itself was left out. */
	readonly elementId?: string | undefined;
	readonly field: string;
	/**
	 * `withheld`: the file was too large to share; `unreadable`: the host could not read it;
	 * otherwise the value was not allowed.
	 */
	readonly reason?: 'invalid' | 'withheld' | 'unreadable' | undefined;
}

const VIEW_ONLY_CODES: ReadonlySet<string> = new Set([
	REMOTE_VALUE_REJECTED,
	REMOTE_MEDIA_WITHHELD,
	REMOTE_MEDIA_UNREADABLE,
	REMOTE_EDIT_DROPPED,
]);

const REJECTIONS = {
	invalid: {
		code: REMOTE_VALUE_REJECTED,
		message: (field: string) =>
			`A collaborator sent a value for ${field} that is not allowed, so it was left out.`,
	},
	withheld: {
		code: REMOTE_MEDIA_WITHHELD,
		message: (field: string) =>
			`A collaborator's file for ${field} is too large to share, so it is not shown.`,
	},
	unreadable: {
		code: REMOTE_MEDIA_UNREADABLE,
		message: (field: string) =>
			`A collaborator's file for ${field} could not be read from its storage, so it is not shown.`,
	},
} as const;

/**
 * Element fields that hold a resource URL, with where each may point. Web URLs are the
 * linked pictures and media a loader keeps when the host allows external content; paths
 * are package parts the loader did not decode.
 */
const ELEMENT_RESOURCES: Readonly<Record<string, ResourceRule>> = {
	imageData: { kind: 'image', web: true },
	originalPictureData: { kind: 'image' },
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

const SLIDE_RESOURCES: Readonly<Record<string, ResourceRule>> = {
	backgroundImage: { kind: 'image', web: true },
};

/** The fields the nested check leaves to the rules above and to {@link sanitizeRemoteElements}. */
const ELEMENT_OWN: ReadonlySet<string> = new Set([...Object.keys(ELEMENT_RESOURCES), 'children']);
const SLIDE_OWN: ReadonlySet<string> = new Set([
	...Object.keys(SLIDE_RESOURCES),
	'elements',
	'notesShapes',
	'customerData',
	'warnings',
]);

const CONTENT_TYPE_FIELDS = [
	'mediaMimeType',
	'modelMimeType',
	'mediaReferenceContentType',
	'oleEmbeddedMimeType',
] as const;

const isRecord = (value: unknown): value is Record<string, unknown> =>
	typeof value === 'object' && value !== null && !Array.isArray(value);

function dropInvalidResources(
	record: Record<string, unknown>,
	rules: Readonly<Record<string, ResourceRule>>,
	rejected: RemoteValueRejection[],
	elementId: string | undefined,
	media: CollaborationMedia | undefined,
): void {
	for (const [field, rule] of Object.entries(rules)) {
		const value = record[field];
		// A URL this page made for the room's bytes is checked against the type they were sent as.
		if (
			value !== undefined &&
			!isAllowedResourceUrl(value, rule) &&
			media?.accepts(value, rule.kind) !== true
		) {
			delete record[field];
			rejected.push(elementId === undefined ? { field } : { elementId, field });
		}
	}
}

/**
 * Check one element read from the shared document, in place, including the children of a
 * group. Returns false when the element has no usable id and must be left out.
 */
export function sanitizeRemoteElement(
	element: Record<string, unknown>,
	rejected: RemoteValueRejection[],
	media?: CollaborationMedia,
): boolean {
	if (typeof element.id !== 'string' || element.id.length === 0) {
		rejected.push({ field: 'id' });
		return false;
	}
	const elementId = safeIdToken(element.id);
	element.id = elementId;
	const originalPicture = element.originalPictureData;
	if (
		typeof originalPicture === 'string' &&
		originalPicture.length > (MAX_PICTURE_EDIT_BYTES / 3) * 4 + 32
	) {
		delete element.originalPictureData;
		rejected.push({ elementId, field: 'originalPictureData' });
	}
	const refuse = (field: string): void => void rejected.push({ elementId, field });
	dropInvalidResources(element, ELEMENT_RESOURCES, rejected, elementId, media);
	takeFields(element, withFiniteGeometry(element, refuse));
	dropInvalidNested(element, ELEMENT_OWN, refuse, media);
	for (const field of CONTENT_TYPE_FIELDS) {
		if (element[field] !== undefined && !isWellFormedContentType(element[field])) {
			delete element[field];
			rejected.push({ elementId, field });
		}
	}
	// A browser types an embedded file by its URL, so a separate type must agree with it.
	const embedded = parseDataUrlHeader(element.oleEmbeddedData);
	if (
		embedded &&
		element.oleEmbeddedMimeType !== undefined &&
		normalizeMimeType(String(element.oleEmbeddedMimeType).split(';', 1)[0]) !== embedded.mime
	) {
		delete element.oleEmbeddedMimeType;
		rejected.push({ elementId, field: 'oleEmbeddedMimeType' });
	}
	if (element.children !== undefined) {
		element.children = Array.isArray(element.children)
			? sanitizeRemoteElements(element.children, rejected, media)
			: [];
	}
	return true;
}

/** {@link sanitizeRemoteElement} over a list, leaving out the elements it refuses. */
export function sanitizeRemoteElements(
	elements: readonly unknown[],
	rejected: RemoteValueRejection[],
	media?: CollaborationMedia,
): PptxElement[] {
	return elements.filter(
		(element) => isRecord(element) && sanitizeRemoteElement(element, rejected, media),
	) as PptxElement[];
}

/** The most characters of customer data a slide may bring, and the most items. */
const MAX_CUSTOMER_DATA = 4_000_000;
const MAX_CUSTOMER_DATA_ITEMS = 256;

const isText = (value: unknown): boolean => value === undefined || typeof value === 'string';

/** Whether every item is XML for a customer data part of its own, and nothing else of the file. */
function isCustomerData(value: unknown): boolean {
	if (!Array.isArray(value) || value.length > MAX_CUSTOMER_DATA_ITEMS) return false;
	let size = 0;
	return value.every((item: unknown) => {
		if (!isRecord(item) || !isText(item.data) || !isText(item.relId)) return false;
		size += typeof item.data === 'string' ? item.data.length : 0;
		return (
			size <= MAX_CUSTOMER_DATA &&
			(item.id === undefined || isOwnPartPlace('customerData', item.id)) &&
			(item.contentType === undefined || isCustomerDataType(item.contentType)) &&
			(item.rawXml === undefined || (isRecord(item.rawXml) && hasOnlyXmlNames(item.rawXml)))
		);
	});
}

/**
 * Whether this client left `field` of the slide out when it read the room. The room keeps such a
 * value: another client may know it, and the deck of the person who shared it has it.
 */
export function isRefusedSlideField(slide: Record<string, unknown>, field: string): boolean {
	const message = REJECTIONS.invalid.message(field);
	return (
		Array.isArray(slide.warnings) &&
		(slide.warnings as PptxCompatibilityWarning[]).some(
			(warning) =>
				warning.code === REMOTE_VALUE_REJECTED &&
				warning.scope === 'slide' &&
				warning.message === message,
		)
	);
}

/**
 * Check the slide-level values of a slide read from the shared document, in place, and record
 * every rejection on it (its own and its elements') as a warning.
 */
export function sanitizeRemoteSlide(
	slide: Record<string, unknown>,
	rejected: RemoteValueRejection[],
	media?: CollaborationMedia,
): void {
	dropInvalidResources(slide, SLIDE_RESOURCES, rejected, undefined, media);
	dropInvalidNested(slide, SLIDE_OWN, (field) => rejected.push({ field }), media);
	// Left out as a whole: a slide without the field keeps the customer data its file has.
	if (slide.customerData !== undefined && !isCustomerData(slide.customerData)) {
		delete slide.customerData;
		rejected.push({ field: 'customerData' });
	}
	if (Array.isArray(slide.notesShapes)) {
		slide.notesShapes = sanitizeRemoteElements(slide.notesShapes, rejected, media);
	}
	if (rejected.length === 0) {
		return;
	}
	const slideId = typeof slide.id === 'string' ? slide.id : undefined;
	const existing = Array.isArray(slide.warnings)
		? (slide.warnings as PptxCompatibilityWarning[])
		: [];
	slide.warnings = [
		...existing,
		...rejected.map((rejection): PptxCompatibilityWarning => ({
			code: REJECTIONS[rejection.reason ?? 'invalid'].code,
			message: REJECTIONS[rejection.reason ?? 'invalid'].message(rejection.field),
			severity: 'warning',
			scope: rejection.elementId === undefined ? 'slide' : 'element',
			...(slideId === undefined ? {} : { slideId }),
			...(rejection.elementId === undefined ? {} : { elementId: rejection.elementId }),
		})),
	];
}

/**
 * The slide as it should be written to the shared document: without the rejection warnings
 * this client recorded, which describe its own view and are not part of the deck.
 */
export function sharedSlideRecord(slide: PptxSlide): Record<string, unknown> {
	shareModel(slide);
	const record = slide as unknown as Record<string, unknown>;
	if (!slide.warnings?.some((warning) => VIEW_ONLY_CODES.has(warning.code))) {
		return record;
	}
	const warnings = slide.warnings.filter((warning) => !VIEW_ONLY_CODES.has(warning.code));
	return { ...record, warnings: warnings.length > 0 ? warnings : undefined };
}
