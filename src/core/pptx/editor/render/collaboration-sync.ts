/**
 * collaboration-sync.ts: Framework-agnostic CRDT sync utilities for the
 * pptx-viewer collaboration stack (Yjs backend).
 *
 * Exports:
 *  - Structural Yjs interfaces (no hard yjs import - bindings pass live instances)
 *  - YjsFactories: factory interface bindings implement using `new Y.Map()` etc.
 *  - writeElementToYMap / readElementFromYMap: PptxElement <-> YMapLike
 *  - writeSlideToYMap / readSlideFromYMap: PptxSlide <-> YMapLike
 *  - writeSlidesToYDoc / readSlidesFromYDoc: PptxSlide[] <-> Y.Doc
 *  - observeYDocSlides: register a change listener on the pptx:slides array
 *  - re-exports of the text codec (collaboration-text-codec.ts)
 *
 * Y.Doc schema:
 *   pptx:slides  - Y.Array of slide Y.Maps
 *   Each slide Y.Map has scalar keys + `_`-prefixed JSON blobs + `elements` + `notesShapes`
 *   (the objects of its notes page, in the same form as its elements)
 *   Each element Y.Map has scalar keys + `_`-prefixed JSON blobs + `textBody`
 *   pptx:edits  - what each edit did to a table, chart, group, notes or comments
 *   pptx:parts  - what the ids of the elements lead to, for whoever lacks the file
 *   textBody is a Y.Text with one delta-op per TextSegment
 *
 * NOTE: packages/tools' pptx-codec.ts implements a similar schema but with
 * different complex-field key prefixes (e.g. `_textStyle` vs `_ts` here); the
 * two doc layouts are NOT interchangeable on the same Y.Doc.
 *
 * Prefer `reconcileSlidesInYDoc` (collaboration-reconcile.ts) over
 * `writeSlidesToYDoc` for live editing: it updates only what changed instead
 * of replacing the whole slides array, so concurrent edits merge per
 * slide/element/field rather than colliding at document granularity.
 */

import type { PptxSlide, PptxElement, TextSegment } from 'ooxml-core/pptx';

import type { Allowance } from '../../core/carried/display';
import {
	ASSET_ELEMENT_FIELDS,
	getAssetsMap,
	isAssetRefKey,
	isAssetVersionKey,
	pruneUnusedAssets,
	readAssetFields,
	writeAssetFields,
} from './collaboration-assets';
import { filesInUse } from './collaboration-media-scan';
import {
	isEditNoteKey,
	holdAwaited,
	isLoggedKey,
	observeEdits,
	type RoomEdits,
	roomEdits,
} from './collaboration-edits';
import { type CollaborationMedia, collaborationMedia } from './collaboration-media';
import { rememberLiveText } from './collaboration-live-text';
import { collectSharedMedia, sharedValue, stringifyShared } from './collaboration-media-token';
import {
	inboundString,
	mapInboundText,
	type MediaValueIssue,
	parseInbound,
} from './collaboration-media-values';
import { noteSentLayouts, sentLayoutPath, showLayout } from './collaboration-layouts';
import { noteSlides, roomParts, warnMissingParts } from './collaboration-parts';
import { isPlainValue } from './collaboration-plain-value';
import {
	droppedEditWarning,
	type RemoteValueRejection,
	sanitizeRemoteElements,
	sanitizeRemoteSlide,
	sharedSlideRecord,
} from './collaboration-remote-values';
import { type RoomValues, roomValues, valuesOfDeck } from './collaboration-room-values';
import type { DeltaOp, YTextLike } from './collaboration-text-codec';
import { sharedTextsOf, takeInText } from './collaboration-shared-texts';
import {
	encodeTextBody,
	decodeDelta,
	decodeTextBody,
	isYTextLike,
} from './collaboration-text-codec';
import type { YTextEditableLike } from './collaboration-text-merge';
import type { TrackedTextPosition } from './collaboration-text-positions';
import type { TextSessionPositions } from './collaboration-text-session';
import { inlineListBodyText } from './inline-list-body';
import { segmentsToPlainText } from './notes-segments';
import { safeIdToken } from '../../../opc/part-name';
import { resourceKindAccepts } from '../../../opc/safe-resource-url';
import { markReceived, shareModel } from '../../core/utils/shared-model';

export * from './collaboration-assets';
export { YDOC_EDIT_STEPS_KEY, YDOC_EDITS_KEY } from './collaboration-edits';
export * from './collaboration-media';
export * from './collaboration-package';
export { attachRoomParts, type PartsViewer } from './collaboration-parts';
export * from './collaboration-remote-values';
export * from './collaboration-text-codec';

// ---------------------------------------------------------------------------
// Structural Yjs interfaces (no 'yjs' import; bindings supply live instances)
// ---------------------------------------------------------------------------

export interface YMapLike {
	get: (key: string) => unknown;
	set: (key: string, value: unknown) => void;
	delete: (key: string) => void;
	forEach: (cb: (value: unknown, key: string) => void) => void;
}

/** Shape of the Yjs transaction passed to (deep) observers. */
export interface YTransactionLike {
	origin?: unknown;
}

export type YDeepObserver = (events?: unknown, transaction?: YTransactionLike) => void;

export interface YArrayLike {
	readonly length: number;
	get: (index: number) => unknown;
	push: (items: unknown[]) => void;
	delete: (index: number, length?: number) => void;
	insert: (index: number, items: unknown[]) => void;
	toArray: () => unknown[];
	observe: (handler: () => void) => void;
	unobserve: (handler: () => void) => void;
	observeDeep: (handler: YDeepObserver) => void;
	unobserveDeep: (handler: YDeepObserver) => void;
}

export interface YDocLike {
	getMap: (name: string) => YMapLike;
	getArray: (name: string) => YArrayLike;
	transact: (fn: () => void, origin?: unknown) => void;
}

export interface YjsFactories {
	createMap: () => YMapLike;
	createArray: () => YArrayLike;
	createText: () => YTextLike;
	/** Track character identities using the binding's existing Yjs runtime. */
	createTextPositions?:
		| ((text: YTextEditableLike) => TextSessionPositions<TrackedTextPosition>)
		| undefined;
}

// ---------------------------------------------------------------------------
// Y.Doc schema constants
// ---------------------------------------------------------------------------

export const YDOC_SLIDES_KEY = 'pptx:slides';
export const YDOC_META_KEY = 'pptx:meta';

export const SCALAR_ELEMENT_KEYS: ReadonlySet<string> = new Set([
	'id',
	'type',
	'x',
	'y',
	'width',
	'height',
	'xEmu',
	'yEmu',
	'widthEmu',
	'heightEmu',
	'rotation',
	'shapeId',
	'relationshipSourcePath',
	'packageFingerprint',
	'skewX',
	'skewY',
	'flipHorizontal',
	'flipVertical',
	'hidden',
	'opacity',
	'text',
	'name',
	'altText',
	'title',
	'isDecorative',
	'preferRelativeResize',
	'liveFeed',
	'oleUpdateAutomatic',
	'shapeType',
	'imagePath',
	'imageData',
	'imageDataEdited',
	'originalPicturePath',
	'svgData',
	'svgPath',
	'cropLeft',
	'cropTop',
	'cropRight',
	'cropBottom',
	'fillRectLeft',
	'fillRectTop',
	'fillRectRight',
	'fillRectBottom',
	'tileOffsetX',
	'tileOffsetY',
	'tileScaleX',
	'tileScaleY',
	'tileFlip',
	'tileAlignment',
	'dpi',
	'pathData',
	'pathWidth',
	'pathHeight',
	'mediaType',
	'mediaPath',
	// The modern clip's own part when it differs from the DrawingML compatibility one.
	'embeddedMediaPath',
	'mediaMimeType',
	'mediaReferenceKind',
	'mediaReferenceName',
	'mediaReferenceContentType',
	'trimStartMs',
	'trimEndMs',
	'posterFramePath',
	'fullScreen',
	'loop',
	'rewindAfterPlaying',
	'fadeInDuration',
	'fadeOutDuration',
	'volume',
	'muted',
	'autoPlay',
	'startMode',
	'playAcrossSlides',
	'hideWhenNotPlaying',
	'isNarration',
	'playbackSpeed',
	'mediaMissing',
	'isLinked',
	'oleTarget',
	'oleProgId',
	'oleName',
	'oleClsId',
	'oleObjectType',
	'oleFileExtension',
	'fileName',
	'externalPath',
	'previewImage',
	'previewImagePath',
	'oleShowAsIcon',
	'oleImgW',
	'oleImgH',
	'oleEmbeddedFileName',
	'oleEmbeddedMimeType',
	'oleEmbeddedByteSize',
	'oleFollowColorScheme',
	// Set by in-place OLE content editing until the next save re-embeds the
	// payload (`ole-edit-commit.ts` in `ooxml-core/pptx`); a plain flag.
	'oleContentDirty',
	'oleFileReplacement',
	// GroupPptxElement: exact EMU for the group's own `a:chOff`/`a:chExt`
	// (child coordinate space). See `group-xfrm-preservation.ts` in
	// `ooxml-core/pptx`.
	'chOffXEmu',
	'chOffYEmu',
	'chExtWidthEmu',
	'chExtHeightEmu',
	'inkPaths',
	'inkColors',
	'inkWidths',
	'inkOpacities',
	'inkTool',
	'inkPartPath',
	'zoomType',
	'zoomImageType',
	'zoomShowBackground',
	'returnToParent',
	'transitionDurationMs',
	'targetSlideIndex',
	'targetSectionId',
	'summaryLayout',
	'modelPath',
	'modelMimeType',
	'posterImage',
	'linkedTxbxId',
	'linkedTxbxSeq',
	'promptText',
	'placeholderType',
	'placeholderSz',
	'placeholderOrient',
	// Resolved from the slide master rather than authored, but it travels with
	// `text` on purpose: the two are compared by the save writer to tell an
	// inherited footer from one edited on this slide. See
	// `collaboration-field-schema.ts`.
	'inheritedPlaceholderText',
]);

export const COMPLEX_ELEMENT_FIELDS: Readonly<Record<string, string>> = {
	textStyle: '_ts',
	shapeStyle: '_ss',
	shapeAdjustments: '_sa',
	adjustmentHandles: '_ah',
	tableData: '_td',
	chartData: '_cd',
	smartArtData: '_smad',
	children: '_ch',
	paragraphIndents: '_pi',
	rawXml: '_rx',
	inheritedTransform: '_it',
	extLstXml: '_elx',
	actionClick: '_ac',
	actionHover: '_av',
	locks: '_lk',
	imageEffects: '_ie',
	cropShape: '_cr',
	bookmarks: '_mb',
	captionTracks: '_ct',
	audioCdStart: '_acd1',
	audioCdEnd: '_acd2',
	rawMediaReferenceXml: '_mrx',
	metadata: '_md',
	groupFill: '_gf',
	groupEffectStyle: '_ges',
	inkPointPressures: '_ipp',
	inkPointTimestamps: '_ipt',
	inkPointTiltX: '_iptx',
	inkPointTiltY: '_ipty',
	inkStrokes: '_cis',
	inkPartRawXml: '_cirx',
	summaryTargets: '_zst',
	extensionXml: '_ext',
	placeholderXml: '_phx',
	customGeometryPaths: '_cgp',
	customGeometryRawData: '_cgr',
	customGeometryAdjustHandlesXY: '_cgx',
	customGeometryAdjustHandlesPolar: '_cgo',
	customGeometryConnectionSites: '_cgc',
	customGeometryTextRect: '_cgt',
	// A 3D model's authored camera, transform and lights (read-only view of `rawXml`).
	scene: '_m3s',
};
const REV_COMPLEX_ELEMENT: Record<string, string> = Object.fromEntries(
	Object.entries(COMPLEX_ELEMENT_FIELDS).map(([k, v]) => [v, k]),
);

export const SCALAR_SLIDE_KEYS: ReadonlySet<string> = new Set([
	'id',
	'rId',
	// The real `p:sldIdLst` id (256+ on a PowerPoint deck). Sections reference
	// it, so peers must agree on it exactly as they do on `rId`.
	'slideId',
	'sourceSlideId',
	'name',
	'layoutPath',
	'layoutName',
	'slideNumber',
	'hidden',
	'sectionName',
	'sectionId',
	'backgroundColor',
	'backgroundImage',
	'backgroundImagePath',
	'packageFingerprint',
	'backgroundGradient',
	'backgroundShadeToTitle',
	'notes',
	'notesCSldName',
	'notesShowMasterShapes',
	'backgroundShowAnimation',
	'showMasterShapes',
	'showMasterPhAnim',
	'isDirty',
]);

export const COMPLEX_SLIDE_FIELDS: Readonly<Record<string, string>> = {
	transition: '_tr',
	animations: '_an',
	animationTimelineAnchors: '_ata',
	nativeAnimations: '_na',
	rawTiming: '_rt',
	notesSegments: '_ns',
	// In older rooms. These are elements of their own now, see `writeSlideToYMap` and `slideFields`.
	notesShapes: '_nsh',
	notesClrMapOverride: '_ncm',
	comments: '_cm',
	warnings: '_wa',
	rawXml: '_rx',
	clrMapOverride: '_cm2',
	guides: '_gu',
	customerData: '_cu',
	activeXControls: '_ax',
	legacyVmlElements: '_lvml',
	backgroundPattern: '_bp',
	backgroundGradientFill: '_bgf',
	backgroundImageProperties: '_bip',
	backgroundStyleRef: '_bsr',
	modernCommentPart: '_mc',
	headerFooterFlags: '_hff',
	slideSynchronization: '_sync',
};
const REV_COMPLEX_SLIDE: Record<string, string> = Object.fromEntries(
	Object.entries(COMPLEX_SLIDE_FIELDS).map(([k, v]) => [v, k]),
);

// ---------------------------------------------------------------------------
// Element serialization
// ---------------------------------------------------------------------------

/**
 * The element as it is written to the room. An embedded audio or video element names only
 * its part; the URL this page plays it from is shared as its `mediaData`, so a participant
 * without the deck's file can play it too. Page-local URLs are written as media tokens by
 * the writers (see collaboration-media-token.ts).
 */
export function sharedElementRecord(
	element: PptxElement,
	media: CollaborationMedia | undefined,
): Record<string, unknown> {
	shareModel(element);
	const rec = element as unknown as Record<string, unknown>;
	if (rec.type !== 'media' || rec.mediaData !== undefined || typeof rec.mediaPath !== 'string') {
		return rec;
	}
	const url = media?.localMediaUrl(rec.mediaPath);
	return url === undefined ? rec : { ...rec, mediaData: url };
}

/** @internal The first wire map of each id, matching the room reader. */
export function wireMapsById(value: unknown): ReadonlyMap<string, YMapLike> {
	const maps = new Map<string, YMapLike>();
	const array = value as YArrayLike | undefined;
	if (typeof array?.toArray === 'function') {
		for (const item of array.toArray()) {
			const map = item as YMapLike | undefined;
			const id = typeof map?.get === 'function' ? map.get('id') : undefined;
			if (typeof id === 'string' && !maps.has(id)) maps.set(id, map!);
		}
	}
	return maps;
}

export function writeElementToYMap(
	element: PptxElement,
	ymap: YMapLike,
	factories: YjsFactories,
	assets: YMapLike,
	media?: CollaborationMedia,
	slideId?: string,
	edits?: RoomEdits,
	previous?: YMapLike,
): void {
	const rec = sharedElementRecord(element, media);
	for (const [key, value] of Object.entries(rec)) {
		if (value === undefined || ASSET_ELEMENT_FIELDS.has(key)) {
			continue;
		}
		if (SCALAR_ELEMENT_KEYS.has(key)) {
			ymap.set(key, sharedValue(value, key, previous?.get(key), previous !== undefined));
		} else if (key === 'textSegments') {
			if (Array.isArray(value)) {
				const ytext = factories.createText();
				encodeTextBody(value, ytext);
				ymap.set('textBody', ytext);
			}
		} else if (COMPLEX_ELEMENT_FIELDS[key]) {
			const name = COMPLEX_ELEMENT_FIELDS[key];
			const next = stringifyShared(value, previous?.get(name), previous !== undefined);
			if (edits && isLoggedKey(name)) {
				edits.write(ymap, [slideId, element.id], name, next, true);
			} else {
				ymap.set(name, next);
			}
		}
	}
	writeAssetFields(rec.id as string, rec, ymap, assets, slideId, previous);
}

/** Pass the top-level string fields of `record` through {@link inboundString}. */
function inboundFields(
	record: Record<string, unknown>,
	fields: Iterable<string>,
	media: CollaborationMedia,
	issues: MediaValueIssue[],
): void {
	for (const field of fields) {
		const value = record[field];
		if (typeof value === 'string') {
			const next = inboundString(media, field, value, issues);
			if (next === undefined) {
				delete record[field];
			} else {
				record[field] = next;
			}
		}
	}
}

/**
 * Read one element. With `media`, the room's media tokens become this page's URLs and the
 * values this viewer must not show are left out; `issues` collects the ones to report. With
 * `edits`, changes made at the same moment are merged; `lost` gets this page's that could not be.
 */
export function readElementFromYMap(
	ymap: YMapLike,
	assets: YMapLike,
	media?: CollaborationMedia,
	issues: MediaValueIssue[] = [],
	slideId?: string,
	edits?: RoomEdits,
	lost: string[] = [],
): PptxElement {
	const element: Record<string, unknown> = {};
	const place = [slideId, ymap.get('id') as string] as const;
	ymap.forEach((value: unknown, key: string) => {
		if (key === 'textBody') {
			if (isYTextLike(value)) {
				try {
					const { doc } = value as { doc?: object | null };
					const texts = doc ? sharedTextsOf(doc) : undefined;
					const whole = texts?.read(value);
					const segments = whole ? decodeDelta([...whole]) : decodeTextBody(value);
					const notice = texts?.lost(value);
					if (notice !== undefined) {
						lost.push(notice);
					}
					element.textSegments = media ? mapInboundText(media, segments, issues) : segments;
				} catch {
					// Formatting nested too deep to follow: the element keeps its plain text.
					issues.push({ field: 'textSegments', reason: 'invalid' });
				}
			}
		} else if (isAssetRefKey(key) || isAssetVersionKey(key) || isEditNoteKey(key)) {
			// Ref pointers are resolved by readAssetFields below; version
			// counters and edit notes are internal sync tokens, never PptxElement fields.
		} else if (REV_COMPLEX_ELEMENT[key]) {
			try {
				const text = edits && isLoggedKey(key) ? edits.read(ymap, place, key, lost) : value;
				element[REV_COMPLEX_ELEMENT[key]] = parseInbound(media, text as string, issues);
			} catch {
				/* skip */
			}
		} else if (key !== '__proto__' && isPlainValue(value)) {
			element[key] = value;
		} else if (SCALAR_ELEMENT_KEYS.has(key)) {
			issues.push({ field: key, reason: 'invalid' });
		}
	});
	// A table whose replacement has yet to arrive: `edits` still knows the one before.
	for (const [key, field] of edits ? Object.entries(REV_COMPLEX_ELEMENT) : []) {
		if (isLoggedKey(key) && ymap.get(key) === undefined) {
			try {
				const text = edits!.read(ymap, place, key, lost);
				if (text !== undefined) {
					element[field] = parseInbound(media, text, issues);
				}
			} catch {
				/* skip */
			}
		}
	}
	readAssetFields(ymap, assets, element);
	if (media) {
		inboundFields(element, Object.keys(element), media, issues);
	}
	if (element.type === 'smartArt') {
		takeInText(element, element.textSegments);
		delete element.textSegments;
		delete element.text;
	}
	// The scalar mirror is last-writer-wins; rich text merges character-wise.
	// Derive its body after a remote merge, but retain legacy scalar-only text
	// when a document has an empty textSegments array and no encoded carriers.
	if (Array.isArray(element.textSegments) && element.textSegments.length > 0) {
		element.text = inlineListBodyText(element.textSegments as TextSegment[]);
	}
	return markReceived(shareModel(element as unknown as PptxElement));
}

// ---------------------------------------------------------------------------
// Slide serialization
// ---------------------------------------------------------------------------

/**
 * The slide's own fields. The objects of its notes page are written as elements, one by one; that
 * there are none any more is said here, or a save would keep those of the file.
 */
export function slideFields(slide: PptxSlide): Record<string, unknown> {
	const { notesShapes } = slide;
	return {
		...sharedSlideRecord(slide),
		layoutPath: sentLayoutPath(slide),
		notesShapes: notesShapes?.length === 0 ? notesShapes : undefined,
	};
}

function writeElements(
	elements: readonly PptxElement[],
	factories: YjsFactories,
	assets: YMapLike,
	media: CollaborationMedia | undefined,
	slideId: string,
	edits?: RoomEdits,
	previous?: unknown,
): YArrayLike {
	const array = factories.createArray();
	const wire = previous === undefined ? undefined : wireMapsById(previous);
	for (const el of elements) {
		const map = factories.createMap();
		writeElementToYMap(el, map, factories, assets, media, slideId, edits, wire?.get(el.id));
		array.push([map]);
	}
	return array;
}

export function writeSlideToYMap(
	slide: PptxSlide,
	ymap: YMapLike,
	factories: YjsFactories,
	assets: YMapLike,
	media?: CollaborationMedia,
	edits?: RoomEdits,
	previous?: YMapLike,
): void {
	const rec = slideFields(slide);
	for (const key of SCALAR_SLIDE_KEYS) {
		if (rec[key] !== undefined) {
			ymap.set(key, sharedValue(rec[key], key, previous?.get(key), previous !== undefined));
		}
	}
	for (const [original, prefixed] of Object.entries(COMPLEX_SLIDE_FIELDS)) {
		const next =
			rec[original] === undefined
				? undefined
				: stringifyShared(rec[original], previous?.get(prefixed), previous !== undefined);
		if (edits && isLoggedKey(prefixed)) {
			edits.write(ymap, [slide.id], prefixed, next, true);
		} else if (next !== undefined) {
			ymap.set(prefixed, next);
		}
	}
	ymap.set(
		'elements',
		writeElements(
			slide.elements,
			factories,
			assets,
			media,
			slide.id,
			edits,
			previous?.get('elements'),
		),
	);
	// Also when there are none: two people who each add the first one add to the same list.
	// `edits` is about the slide's own elements, whose ids these may share.
	const notesShapes = writeElements(
		slide.notesShapes ?? [],
		factories,
		assets,
		media,
		slide.id,
		undefined,
		previous?.get('notesShapes'),
	);
	ymap.set('notesShapes', notesShapes);
}

/**
 * Read a list of elements; what `media` had to leave out is added to `rejected`. With `edits`,
 * changes made at the same moment are merged, and `onLost` gets those that could not be.
 */
function readElements(
	array: YArrayLike | undefined,
	assets: YMapLike,
	media: CollaborationMedia | undefined,
	rejected: RemoteValueRejection[],
	slideId?: string,
	edits?: RoomEdits,
	onLost?: (elementId: string, note: string) => void,
): PptxElement[] {
	const elements: PptxElement[] = [];
	const seen = new Set<string>();
	for (let i = 0; i < (array?.length ?? 0); i++) {
		const issues: MediaValueIssue[] = [];
		const lost: string[] = [];
		const element = readElementFromYMap(
			array!.get(i) as YMapLike,
			assets,
			media,
			issues,
			slideId,
			edits,
			lost,
		);
		const id = (element as { id?: unknown }).id;
		// Two people undoing one deletion leave the shape twice. The first copy counts, which is
		// also the one the next write keeps (`reconcileYArrayById`).
		if (typeof id === 'string') {
			if (seen.has(id)) {
				continue;
			}
			seen.add(id);
		}
		for (const { field, reason } of issues) {
			rejected.push(typeof id === 'string' ? { elementId: id, field, reason } : { field, reason });
		}
		if (typeof id === 'string') {
			lost.forEach((note) => onLost?.(id, note));
		}
		elements.push(element);
	}
	return elements;
}

/**
 * Read one slide written by any peer. Its elements and resource fields are checked on the
 * way out (see collaboration-remote-values.ts), so what is returned is safe to render.
 */
export function readSlideFromYMap(
	ymap: YMapLike,
	assets: YMapLike,
	media?: CollaborationMedia,
	edits?: RoomEdits,
): PptxSlide {
	const slide: Record<string, unknown> = {};
	const slideIssues: MediaValueIssue[] = [];
	const lost: string[] = [];
	const slideId = ymap.get('id') as string | undefined;
	const lostOn: [elementId: string | undefined, note: string][] = [];
	for (const key of SCALAR_SLIDE_KEYS) {
		const v = ymap.get(key);
		if (!isPlainValue(v)) {
			slideIssues.push({ field: key, reason: 'invalid' });
		} else if (v !== undefined) {
			slide[key] = v;
		}
	}
	for (const [prefixed, original] of Object.entries(REV_COMPLEX_SLIDE)) {
		const own = ymap.get(prefixed) as string | undefined;
		const v = edits && isLoggedKey(prefixed) ? edits.read(ymap, [slideId], prefixed, lost) : own;
		if (v !== undefined) {
			try {
				slide[original] = parseInbound(media, v, slideIssues);
				if (original === 'notesSegments' && v !== own) {
					slide.notes = segmentsToPlainText(slide[original] as TextSegment[]);
				}
			} catch {
				/* skip */
			}
		}
	}
	lostOn.push(...lost.map((note): [undefined, string] => [undefined, note]));
	if (media) {
		inboundFields(slide, SCALAR_SLIDE_KEYS, media, slideIssues);
	}
	const rejected: RemoteValueRejection[] = slideIssues.map(({ field, reason }) => ({
		field,
		reason,
	}));
	const listOf = (key: string) => ymap.get(key) as YArrayLike | undefined;
	const elements = readElements(
		listOf('elements'),
		assets,
		media,
		rejected,
		slideId,
		edits,
		(elementId, note) => lostOn.push([elementId, note]),
	);
	slide.elements = sanitizeRemoteElements(elements, rejected, media);
	const notesShapes = readElements(listOf('notesShapes'), assets, media, rejected);
	if (notesShapes.length > 0) {
		slide.notesShapes = notesShapes;
	}
	sanitizeRemoteSlide(slide, rejected, media);
	if (lostOn.length > 0) {
		const warnings = Array.isArray(slide.warnings) ? (slide.warnings as unknown[]) : [];
		slide.warnings = [
			...warnings,
			...lostOn.map(([elementId, note]) =>
				droppedEditWarning(
					String(slide.id),
					elementId === undefined ? undefined : safeIdToken(elementId),
					note,
				),
			),
		];
	}
	return shareModel(slide as unknown as PptxSlide);
}

// ---------------------------------------------------------------------------
// Y.Doc-level helpers
// ---------------------------------------------------------------------------

// Collect through the real serializer so new media fields, assets, and text attributes
// are covered without maintaining a second list of fields or changing the room.
const ignore = () => {};
const discardMap: YMapLike = { get: () => undefined, set: ignore, delete: ignore, forEach: ignore };
const discardFactories: YjsFactories = {
	createMap: () => discardMap,
	createArray: () => ({
		length: 0,
		get: () => undefined,
		push: ignore,
		delete: ignore,
		insert: ignore,
		toArray: () => [],
		observe: ignore,
		unobserve: ignore,
		observeDeep: ignore,
		unobserveDeep: ignore,
	}),
	createText: () => ({ insert: ignore, toDelta: () => [], toString: () => '' }),
};

/** @internal The media needed by a synchronous write to a host-only room. */
export function collectHostMediaIds(
	slides: readonly PptxSlide[],
	ydoc: YDocLike,
	media: CollaborationMedia,
): Set<string> | undefined {
	if (!media.requiresHostStorage()) return undefined;
	const previous = wireMapsById(ydoc.getArray(YDOC_SLIDES_KEY));
	const assets = getAssetsMap(ydoc);
	const readOnlyAssets: YMapLike = { ...discardMap, get: (key) => assets.get(key) };
	return collectSharedMedia(() => {
		for (const slide of slides) {
			writeSlideToYMap(
				slide,
				discardMap,
				discardFactories,
				readOnlyAssets,
				media,
				undefined,
				previous.get(slide.id),
			);
		}
	}, media.dataUrlIds());
}

/**
 * Store the pending media for a deck before writing it to a host-only room. This
 * never changes the room. When it resolves, recheck that the edit is still current
 * before writing the same candidate slides; discard a stale candidate rather than
 * reconciling its old state over concurrent edits. Rejects on cancellation or upload
 * failure. Calling again retries failed uploads.
 */
export async function prepareSlidesForHostMedia(
	slides: readonly PptxSlide[],
	ydoc: YDocLike,
	signal?: AbortSignal,
): Promise<void> {
	signal?.throwIfAborted();
	const media = collaborationMedia(ydoc);
	const ids = collectHostMediaIds(slides, ydoc, media);
	if (ids) await media.prepareHosted(ids, signal);
}

/**
 * Replace the full slides array in the Y.Doc. Coarse: prefer
 * `reconcileSlidesInYDoc` for live editing; this remains suitable for
 * one-shot seeding of an empty document.
 */
export function writeSlidesToYDoc(
	slides: PptxSlide[],
	ydoc: YDocLike,
	factories: YjsFactories,
	origin?: unknown,
): void {
	const assets = getAssetsMap(ydoc);
	const media = collaborationMedia(ydoc);
	const shared = collectSharedMedia(
		() =>
			ydoc.transact(() => {
				const hosted = collectHostMediaIds(slides, ydoc, media);
				if (hosted) media.assertHosted(hosted);
				notePublishing(ydoc, slides);
				if (hosted) media.publishHosted(hosted);
				const arr = ydoc.getArray(YDOC_SLIDES_KEY);
				const previous = wireMapsById(arr);
				const replacement = slides.map((slide) => {
					const map = factories.createMap();
					writeSlideToYMap(slide, map, factories, assets, media, undefined, previous.get(slide.id));
					return map;
				});
				if (arr.length > 0) arr.delete(0, arr.length);
				roomEdits(ydoc).clear();
				arr.push(replacement);
				pruneUnusedAssets(assets, filesInUse(ydoc).assets);
			}, origin),
		media.dataUrlIds(),
	);
	void media.upload(shared, origin);
}

function readRoom(
	ydoc: YDocLike,
	values: RoomValues,
	media = collaborationMedia(ydoc),
): PptxSlide[] {
	const assets = getAssetsMap(ydoc);
	const edits = roomEdits(ydoc);
	const arr = ydoc.getArray(YDOC_SLIDES_KEY);
	const slides: PptxSlide[] = [];
	const seen = new Set<string>();
	for (let i = 0; i < arr.length; i++) {
		const map = arr.get(i) as YMapLike;
		const id = typeof map?.get === 'function' ? map.get('id') : undefined;
		if (typeof id === 'string') {
			if (seen.has(id)) {
				continue;
			}
			seen.add(id);
		}
		const slide = readSlideFromYMap(map, assets, media, edits);
		showLayout(roomParts(ydoc).layouts, slide);
		values.received(slide);
		warnMissingParts(ydoc, slide, slides.length);
		slides.push(slide);
	}
	noteSlides(ydoc, slides, values.parts);
	return slides;
}

/** Who put what into the room; a writer tells it first what it is about to write. */
const valuesOfRoom = (ydoc: YDocLike): RoomValues =>
	roomValues(ydoc, (room, values) => void readRoom(room as YDocLike, values));

/**
 * The deck shown while this page enters a room. Call it before the room is read or written: what
 * the person made in a room this deck was in before stays theirs, and what others made does not
 * become theirs.
 */
export function continueRoomValues(ydoc: YDocLike, shown: readonly PptxSlide[]): void {
	const deck = valuesOfDeck(shown);
	if (deck) {
		valuesOfRoom(ydoc).continueWith(deck);
	}
}

/** Note whose values `slides` have, just before they are written to the room. */
export function notePublishing(ydoc: YDocLike, slides: readonly PptxSlide[]): void {
	const values = valuesOfRoom(ydoc);
	const deck = valuesOfDeck(slides);
	// Slides read from a file, none of which was in a room: another file was opened.
	const isNew = !deck && slides.some(({ rawXml }) => typeof rawXml === 'object');
	if (deck) {
		values.continueWith(deck);
	} else if (isNew) {
		values.startOver(ydoc);
	}
	values.publishing(slides);
	noteSlides(ydoc, slides, values.parts, isNew);
	// Another file can have other layouts under the paths that the room has now.
	const inRoom = isNew ? undefined : wireMapsById(ydoc.getArray(YDOC_SLIDES_KEY));
	noteSentLayouts(roomParts(ydoc).layouts, slides, (id) => inRoom?.get(id)?.get('layoutPath'));
}

/**
 * What the session that shows `slides` still takes of the files of its elements; `undefined` when
 * they are not shown in one. The room itself keeps to the same budget.
 */
export function roomSpace(slides: readonly PptxSlide[]): Allowance | undefined {
	const spaces = (valuesOfDeck(slides)?.rooms() ?? []).flatMap(
		(ydoc) => collaborationMedia(ydoc as YDocLike).space() ?? [],
	);
	if (spaces.length === 0) return undefined;
	return {
		left: Math.min(...spaces.map(({ left }) => left)),
		hostStoresFiles: spaces.every(({ hostStoresFiles }) => hostStoresFiles),
	};
}

/** Tell the room's record of values that `delta` is about to be typed into it at this page. */
export const noteLocalText = (ydoc: YDocLike, delta: readonly DeltaOp[]): void =>
	valuesOfRoom(ydoc).typing(delta);

/**
 * Read the deck from the document. A slide id that appears more than once (two
 * peers seeded the same empty room concurrently) is read once, from its first
 * copy, which is also the copy `reconcileSlidesInYDoc` keeps.
 */
export function readSlidesFromYDoc(ydoc: YDocLike): PptxSlide[] {
	const slides = readRoom(ydoc, valuesOfRoom(ydoc));
	rememberLiveText(ydoc, slides);
	return slides;
}

/**
 * Read the current room for export with writer-ready shared media, regardless of how it
 * is displayed. Resolving a token may start a host read; retry once the media has arrived.
 * This does not wait for unpublished local edits. Commit those before preparing the export.
 */
export function readSlidesForExport(ydoc: YDocLike): PptxSlide[] {
	const media = collaborationMedia(ydoc);
	let unresolved = false;
	const resolvedTypes = new Map<string, string>();
	const slides = readRoom(ydoc, valuesOfRoom(ydoc), {
		...media,
		sharesDataUrls: () => false,
		noteInlineDataUrl: ignore,
		resolve(id) {
			try {
				const result = media.resolve(id, true);
				if ('missing' in result) unresolved = true;
				else if (result.type !== undefined) resolvedTypes.set(result.url, result.type);
				return result;
			} catch (error) {
				// A failed conversion in a complex field must not be silently skipped.
				unresolved = true;
				throw error;
			}
		},
		accepts(url, kind) {
			const type = typeof url === 'string' ? resolvedTypes.get(url) : undefined;
			if (type === undefined) return media.accepts(url, kind);
			const accepted = resourceKindAccepts(kind, type);
			if (!accepted) unresolved = true;
			return accepted;
		},
	});
	if (unresolved) throw new Error('Collaboration media is not ready for export');
	return slides;
}

/**
 * Observe (deeply) the pptx:slides array, and the room's media (the bytes of a picture
 * arrive after the slide that shows it) and this viewer's media settings. The handler
 * receives the Yjs events plus the transaction, so callers can skip their own writes by
 * checking `transaction.origin` (see LOCAL_SYNC_ORIGIN in collaboration-reconcile.ts).
 */
export function observeYDocSlides(ydoc: YDocLike, onChange: YDeepObserver): () => void {
	const arr = ydoc.getArray(YDOC_SLIDES_KEY);
	const onAwaited = (): void => holdAwaited(ydoc, arr);
	arr.observeDeep(onAwaited);
	arr.observeDeep(onChange);
	const unobserveMedia = collaborationMedia(ydoc).observe(onChange);
	const unobserveEdits = observeEdits(ydoc, arr, onChange);
	return () => {
		arr.unobserveDeep(onAwaited);
		arr.unobserveDeep(onChange);
		unobserveMedia();
		unobserveEdits();
	};
}
