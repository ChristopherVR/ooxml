// Compatibility exports: document operations live in ooxml-core.
import type { PptxSlide } from 'ooxml-core/pptx';
import {
	readSlidesFromYDoc as coreReadSlidesFromYDoc,
	writeSlidesToYDoc as coreWriteSlidesToYDoc,
	type YDocLike,
	type YjsFactories,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';
import { rememberRoomSlides } from './notes/pending-notes';

export { createPackageSlideDisplay } from './collaboration-package-display';

export function readSlidesFromYDoc(doc: YDocLike): PptxSlide[] {
	const slides = coreReadSlidesFromYDoc(doc);
	rememberRoomSlides(doc, slides);
	return slides;
}

export function writeSlidesToYDoc(
	...args: Parameters<typeof coreWriteSlidesToYDoc>
): ReturnType<typeof coreWriteSlidesToYDoc> {
	const [slides, doc] = args;
	rememberRoomSlides(doc, slides);
	return coreWriteSlidesToYDoc(...args);
}

export {
	YDOC_ASSETS_KEY,
	ASSET_ELEMENT_FIELDS,
	assetVersionKey,
	isAssetVersionKey,
	assetKey,
	getAssetsMap,
	isAssetRefKey,
	writeAssetFields,
	reconcileAssetFields,
	readAssetFields,
	isYTextLike,
	encodeTextBody,
	encodeSegmentsToDelta,
	decodeDelta,
	decodeTextBody,
	YDOC_SLIDES_KEY,
	YDOC_META_KEY,
	SCALAR_ELEMENT_KEYS,
	COMPLEX_ELEMENT_FIELDS,
	SCALAR_SLIDE_KEYS,
	COMPLEX_SLIDE_FIELDS,
	writeElementToYMap,
	readElementFromYMap,
	writeSlideToYMap,
	readSlideFromYMap,
	YDOC_EDIT_STEPS_KEY,
	YDOC_EDITS_KEY,
	observeYDocSlides,
	collaborationMedia,
	configureCollaborationMedia,
	continueRoomValues,
	roomSpace,
	MAX_SHARED_MEDIA_BYTES,
	MAX_PEER_TO_PEER_MEDIA_BYTES,
	YDOC_MEDIA_KEY,
	HOST_MEDIA_LOADED_ORIGIN,
	MAX_MEDIA_REFERENCE_LENGTH,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';
export type {
	DeltaOp,
	YTextLike,
	YMapLike,
	YTransactionLike,
	YDeepObserver,
	YArrayLike,
	YDocLike,
	YjsFactories,
	CollaborationMedia,
	CollaborationMediaOptions,
	HostMedia,
	MediaResolution,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';
