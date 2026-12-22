// Compatibility exports: document operations live in ooxml-core.
export {
	awaitedValues,
	createRoomBaseline,
	notedEdits,
	rebaseTextSegments,
	roomEdits,
	LOCAL_SYNC_ORIGIN,
	rebaseSlides,
	reconcileElementTextBody,
	reconcileElementYMap,
	reconcileSlideYMap,
	reconcileSlidesInYDoc,
	removeDuplicateSlidesInYDoc,
} from 'ooxml-core/pptx/editor/render/collaboration-reconcile';
export type { EditStep, RoomBaseline } from 'ooxml-core/pptx/editor/render/collaboration-reconcile';
