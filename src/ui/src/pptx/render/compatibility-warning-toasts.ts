/**
 * compatibility-warning-toasts.ts: turn `handler.getCompatibilityWarnings()`
 * output into the toast list a binding should show.
 *
 * Core's `PptxCompatibilityService` (and a handful of save-path modules that
 * report through it) already flags every markup pattern it silently drops or
 * approximates: unmodelled OOXML it round-trips only via `rawXml`, an
 * external image reference that can't be embedded, signatures stripped on
 * save, a chart's embedded workbook it couldn't write back to, and so on. No
 * binding read `getCompatibilityWarnings()` at all, so an author saving a
 * deck that quietly lost fidelity had no way to know from the UI.
 *
 * This module is deliberately just a lookup: it does not decide WHEN to call
 * `getCompatibilityWarnings()` (after load, after save, ...), only how to
 * turn whatever it returns into toast descriptors with translated copy.
 *
 * Framework-agnostic: no React, Vue, Angular, Svelte or DOM imports.
 */

import type { UpdateRefusalCode } from 'ooxml-core/collab';
import {
	REMOTE_EDIT_DROPPED,
	REMOTE_MEDIA_UNREADABLE,
	REMOTE_MEDIA_UNSENT,
	REMOTE_MEDIA_WITHHELD,
	REMOTE_PART_MISSING,
	REMOTE_VALUE_REJECTED,
} from 'ooxml-core/pptx/editor/render/collaboration-sync';

/** The `PptxCompatibilityWarning` fields this module reads. Declared structurally. */
export interface CompatibilityWarningSource {
	readonly code: string;
	readonly severity: 'info' | 'warning';
	readonly slideId?: string;
	readonly elementId?: string;
	readonly xmlPath?: string;
	/** The object it is about; such places are listed under the message. */
	readonly place?: Place | undefined;
}

interface Place {
	readonly slide: number;
	readonly name?: string | undefined;
	readonly isSound?: true | undefined;
	readonly isLayout?: true | undefined;
	readonly tooLarge?: true | undefined;
}

export interface CompatibilityWarningToast {
	/** Stable per-code id, since toasts are deduped by code (see module docs). */
	readonly id: string;
	readonly code: string;
	readonly severity: 'info' | 'warning';
	readonly messageKey: string;
	/**
	 * The message already translated, shown instead of looking `messageKey` up (a notice worded
	 * outside the PowerPoint dictionary, such as the signature load notice).
	 */
	readonly text?: string;
	/** `{{code}}` for the generic fallback key; `undefined` for a mapped code. */
	readonly params?: Readonly<Record<string, string>>;
	/**
	 * Messages translated and joined (`pptx.compatibility.partSeparator`) into the `{{parts}}`
	 * param of `messageKey`, for a summary built from counts (the PDF export notice).
	 */
	readonly parts?: readonly ToastMessagePart[];
	/** Translated lines listed under a Details expander. */
	readonly details?: readonly ToastMessagePart[];
}

/** One translatable message of a toast. */
export interface ToastMessagePart {
	readonly key: string;
	readonly params?: Readonly<Record<string, string>>;
}

/**
 * Every `PptxCompatibilityWarning.code` core's compatibility reporter and
 * save-path modules currently emit (grepped across
 * `ooxml-core/src/pptx/core/services/PptxCompatibilityService.ts`,
 * `compatibility-alternate-content.ts`, and every `reportWarning(...)` call
 * site), mapped to its i18n key. A code not in this table falls back to
 * {@link GENERIC_MESSAGE_KEY} with the raw code as a `{{code}}` param, so a
 * future warning code degrades to a readable (if untranslated) toast instead
 * of being silently dropped.
 */
const CODE_MESSAGE_KEYS: Readonly<Record<string, string>> = {
	ODP_TEXT_ONLY_IMPORT: 'pptx.compatibility.odpTextOnlyImport',
	ANIMATION_COLOR_TYPEWRITER_APPROXIMATED:
		'pptx.compatibility.animationColorTypewriterApproximated',
	UNMODELLED_PRESENTATION_MARKUP: 'pptx.compatibility.unmodelledPresentationMarkup',
	UNMODELLED_SLIDE_MARKUP: 'pptx.compatibility.unmodelledSlideMarkup',
	UNMODELLED_SHAPE_PROPERTY: 'pptx.compatibility.unmodelledShapeProperty',
	UNMODELLED_TEXT_BODY_MARKUP: 'pptx.compatibility.unmodelledTextBodyMarkup',
	UNMODELLED_BLIP_FILL_MARKUP: 'pptx.compatibility.unmodelledBlipFillMarkup',
	UNMODELLED_IMAGE_EFFECT: 'pptx.compatibility.unmodelledImageEffect',
	EXTERNAL_IMAGE_REFERENCE: 'pptx.compatibility.externalImageReference',
	SLIDE_SYNCHRONIZATION_METADATA: 'pptx.compatibility.slideSynchronizationMetadata',
	UNSUPPORTED_ALTERNATE_CONTENT_CHOICE: 'pptx.compatibility.unsupportedAlternateContentChoice',
	// The graphic-frame limitations (GRAPHIC_FRAME_LIMITATIONS in core's
	// compatibility-child-sets.ts) had no entry, so their toast showed the
	// generic message with the raw code.
	PARTIAL_OLE_SUPPORT: 'pptx.compatibility.partialOleSupport',
	PARTIAL_INK_SUPPORT: 'pptx.compatibility.partialInkSupport',
	UNSUPPORTED_GRAPHIC_FRAME: 'pptx.compatibility.unsupportedGraphicFrame',
	'group-depth-exceeded': 'pptx.compatibility.groupDepthExceeded',
	OPTIONAL_PART_NOT_READ: 'pptx.compatibility.optionalPartNotRead',
	SAVE_UNREAD_PART_KEPT: 'pptx.compatibility.saveUnreadPartKept',
	SAVE_NOTES_RELATIONSHIP_MISSING: 'pptx.compatibility.saveNotesRelationshipMissing',
	SAVE_NOTES_PART_MISSING: 'pptx.compatibility.saveNotesPartMissing',
	SAVE_ANIMATION_TRIGGER_REMOVED: 'pptx.compatibility.saveAnimationTriggerRemoved',
	SAVE_NOTES_OBJECTS_INCOMPLETE: 'pptx.compatibility.saveNotesObjectsIncomplete',
	SAVE_NOTES_UPDATE_SKIPPED: 'pptx.compatibility.saveNotesUpdateSkipped',
	CHART_EXTERNAL_DATA_WRITEBACK_UNSUPPORTED:
		'pptx.compatibility.chartExternalDataWritebackUnsupported',
	CHART_EMBEDDED_WORKBOOK_MISSING: 'pptx.compatibility.chartEmbeddedWorkbookMissing',
	CHART_EMBEDDED_WORKBOOK_UNREADABLE: 'pptx.compatibility.chartEmbeddedWorkbookUnreadable',
	CHART_EMBEDDED_WORKBOOK_PARTIAL_WRITEBACK:
		'pptx.compatibility.chartEmbeddedWorkbookPartialWriteback',
	SAVE_PICTURE_MISSING: 'pptx.compatibility.savePictureMissing',
	SAVE_IMAGE_PAYLOAD_UNSUPPORTED: 'pptx.compatibility.saveImagePayloadUnsupported',
	SAVE_MEDIA_PAYLOAD_UNSUPPORTED: 'pptx.compatibility.saveMediaPayloadUnsupported',
	SAVE_CARRIED_PART_LEFT_OUT: 'pptx.compatibility.saveCarriedPartLeftOut',
	SAVE_SHARED_PART_LEFT_OUT: 'pptx.compatibility.saveSharedPartLeftOut',
	SAVE_ELEMENT_SKIPPED: 'pptx.compatibility.saveElementSkipped',
	SAVE_SLIDE_JUMP_TARGET_MISSING: 'pptx.compatibility.saveSlideJumpTargetMissing',
	SAVE_SHAPE_ADJUSTMENT_INVALID_GUIDE: 'pptx.compatibility.saveShapeAdjustmentInvalid',
	SAVE_SIGNATURES_STRIPPED: 'pptx.compatibility.saveSignaturesStripped',
	SAVE_GROUP_CHILD_SKIPPED: 'pptx.compatibility.saveGroupChildSkipped',
	SAVE_ANIMATION_SOUND_PAYLOAD_UNSUPPORTED:
		'pptx.compatibility.saveAnimationSoundPayloadUnsupported',
	SAVE_BACKGROUND_IMAGE_UNSUPPORTED: 'pptx.compatibility.saveBackgroundImageUnsupported',
	SHAPE_ID_DEDUPLICATED: 'pptx.compatibility.shapeIdDeduplicated',
	SAVE_TRANSITION_SOUND_PAYLOAD_UNSUPPORTED:
		'pptx.compatibility.saveTransitionSoundPayloadUnsupported',
	DIAGRAM_RELATIONSHIP_IDS_INCOMPLETE: 'pptx.compatibility.diagramRelationshipIdsIncomplete',
	EXPORT_BACKEND_UNAVAILABLE: 'pptx.compatibility.exportBackendUnavailable',
	EMBEDDED_FONT_RESTRICTED: 'pptx.compatibility.embeddedFontRestricted',
	EMBEDDED_FONT_NOT_EMBEDDABLE: 'pptx.compatibility.embeddedFontNotEmbeddable',
	// Recorded as slides are read from a collaboration room, not at load (core's
	// `collaboration-remote-values.ts`); see {@link createRemoteValueNotifier}.
	[REMOTE_VALUE_REJECTED]: 'pptx.compatibility.collaborationValueRejected',
	[REMOTE_MEDIA_WITHHELD]: 'pptx.compatibility.collaborationMediaWithheld',
	[REMOTE_MEDIA_UNSENT]: 'pptx.compatibility.collaborationMediaUnsent',
	[REMOTE_EDIT_DROPPED]: 'pptx.compatibility.collaborationEditDropped',
	[REMOTE_MEDIA_UNREADABLE]: 'pptx.compatibility.collaborationMediaUnreadable',
	[REMOTE_PART_MISSING]: 'pptx.compatibility.collaborationPartMissing',
};

/** No warning of a file has such a code. */
const isRoomCode = (code: string): boolean => code.startsWith('COLLABORATION_');

/** Fallback key for a warning code with no entry in {@link CODE_MESSAGE_KEYS}. */
const GENERIC_MESSAGE_KEY = 'pptx.compatibility.generic';

const isSame = (a: ToastMessagePart, b: ToastMessagePart): boolean =>
	JSON.stringify(a) === JSON.stringify(b);

/** A line of the details: which object it is about. */
function placeLine({ slide, name, isSound, isLayout, tooLarge }: Place): ToastMessagePart {
	const params = { number: String(slide), name: name ?? '' };
	if (isSound) return { key: 'pptx.compatibility.soundOnSlide', params };
	if (isLayout) return { key: 'pptx.compatibility.layoutOnSlide', params };
	if (!name) return { key: 'pptx.compare.slideNumber', params };
	return { key: `pptx.compatibility.objectOnSlide${tooLarge ? 'TooLarge' : ''}`, params };
}

/**
 * Map `getCompatibilityWarnings()` output to the toast list a binding should
 * show, deduped by code.
 *
 * Core already dedupes exact repeats (same code + scope + ids), but a save
 * touching fifty images with the same unsupported payload still reports
 * fifty warnings sharing one code; surfacing fifty identical toasts would be
 * worse than surfacing none, so this collapses to one toast per code. The
 * FIRST warning for a code decides that toast's severity, matching how a
 * user reads a deduped list: the earliest (usually most encompassing) case.
 */
export function compatibilityWarningToasts(
	warnings: readonly CompatibilityWarningSource[],
): CompatibilityWarningToast[] {
	const seen = new Map<string, CompatibilityWarningToast & { details?: ToastMessagePart[] }>();
	for (const warning of warnings) {
		const line = warning.place && placeLine(warning.place);
		const known = seen.get(warning.code);
		if (known) {
			// A picture and its original can both be missing: one object, one line.
			if (line && !known.details?.some((other) => isSame(other, line))) known.details?.push(line);
			continue;
		}
		const messageKey = CODE_MESSAGE_KEYS[warning.code];
		seen.set(warning.code, {
			id: warning.code,
			code: warning.code,
			severity: warning.severity,
			messageKey: messageKey ?? GENERIC_MESSAGE_KEY,
			params: messageKey ? undefined : { code: warning.code },
			...(line && { details: [line] }),
		});
	}
	return [...seen.values()];
}

/**
 * The notices of a room among `toasts`. A newly loaded deck does not take them away: somebody who
 * joins often gets the room before their own file is open.
 */
export const roomNotices = (
	toasts: readonly CompatibilityWarningToast[],
): CompatibilityWarningToast[] => toasts.filter(({ code }) => isRoomCode(code));

interface SavedWarnings {
	readonly deck: { markCompatibilityWarningsRead?: (told: never) => void };
	readonly warnings: readonly CompatibilityWarningSource[];
}

const savedWarnings = new WeakMap<Uint8Array, SavedWarnings>();
/** Per deck, the losses of its last delivered save, all of them shown. */
const shownLosses = new WeakMap<object, Set<string>>();

/** What was lost and where: the same loss in another place is news. */
const lossKey = ({ code, slideId, elementId, xmlPath }: CompatibilityWarningSource) =>
	JSON.stringify([code, slideId, elementId, xmlPath]);

/** Remember what a save of `deck` lost with the bytes it made, until they are delivered. */
export function rememberSaveWarnings(
	deck: SavedWarnings['deck'],
	bytes: Uint8Array,
	warnings: readonly (CompatibilityWarningSource & { readonly scope?: string })[],
): void {
	const lost = warnings.filter(({ scope, severity }) => scope === 'save' && severity === 'warning');
	savedWarnings.set(bytes, { deck, warnings: lost });
}

/**
 * The toasts for a delivered save, one per code, and none that a load showed. A loss (its code,
 * slide, element and part) that the save before also had is not repeated; one that is back after a
 * save without it is new.
 */
export function takeSaveWarningToasts(bytes: Uint8Array): CompatibilityWarningToast[] {
	const saved = savedWarnings.get(bytes);
	if (!saved) return [];
	savedWarnings.delete(bytes);
	// The next save need not repeat these. Others, such as those of a later autosave, stay unread.
	saved.deck.markCompatibilityWarningsRead?.(saved.warnings as never);
	const shown = shownLosses.get(saved.deck);
	shownLosses.set(saved.deck, new Set(saved.warnings.map(lossKey)));
	const fresh = saved.warnings.filter((warning) => !shown?.has(lossKey(warning)));
	return compatibilityWarningToasts(fresh);
}

/** A slide's own warnings, structurally. */
interface SlideWarningsSource {
	readonly id?: string;
	readonly warnings?: readonly (CompatibilityWarningSource & { readonly message?: string })[];
}

/**
 * Watch the slides a binding adopts from a collaboration room for values a
 * peer sent that were left out (`COLLABORATION_REMOTE_VALUE_REJECTED`), or for a
 * picture or media file a peer could not share because it is too large
 * (`COLLABORATION_MEDIA_WITHHELD`, `COLLABORATION_MEDIA_UNSENT` for who has it) or this participant could not read from the
 * host's storage (`COLLABORATION_MEDIA_UNREADABLE`), or for this person's own unshared change to a
 * table, chart, group, notes or comments that could not be kept (`COLLABORATION_EDIT_DROPPED`), or
 * for objects whose original data did not arrive (`COLLABORATION_PART_MISSING`).
 * Returns a function to call with each newly adopted slide list: it gives the
 * toast to show when the list carries a rejection not reported before, and
 * `undefined` otherwise, so a dismissed toast only returns for new content.
 * Every binding adds the toast to its stack through its usual notice path.
 */
export function createRemoteValueNotifier(): (
	slides: readonly SlideWarningsSource[],
) => CompatibilityWarningToast | undefined {
	const reported = new Set<string>();
	return (slides) => {
		let fresh: CompatibilityWarningSource | undefined;
		const warnings = remoteValueWarnings(slides);
		for (const warning of warnings) {
			const key = `${warning.slideId ?? ''}|${warning.elementId ?? ''}|${warning.message ?? ''}`;
			if (reported.has(key)) continue;
			fresh ??= warning;
			// One of another kind waits for the next time, as there is one toast at once.
			if (warning.code === fresh.code) reported.add(key);
		}
		// The toast takes the place of the one before, so it lists every object.
		const code = fresh?.code;
		return fresh && compatibilityWarningToasts(warnings.filter((other) => other.code === code))[0];
	};
}

/** Every collaboration rejection warning `slides` carry. */
export function remoteValueWarnings(
	slides: readonly SlideWarningsSource[],
): (CompatibilityWarningSource & { readonly message?: string })[] {
	return slides.flatMap((slide) => (slide.warnings ?? []).filter(({ code }) => isRoomCode(code)));
}

/**
 * File > New in a shared session: the new slides would replace everyone's, and the others would
 * save them over the shared file. The command does nothing but show this.
 */
export const NEW_WHILE_SHARED_TOAST: CompatibilityWarningToast = {
	id: 'new-while-shared',
	code: 'NEW_WHILE_SHARED',
	severity: 'warning',
	messageKey: 'pptx.collaboration.newWhileShared',
};

/** Toast code of a refused collaboration update; one toast at a time, whatever the reason. */
export const COLLABORATION_REFUSED = 'COLLABORATION_UPDATE_REFUSED';

const REFUSAL_MESSAGE_KEYS: Readonly<Record<UpdateRefusalCode, string>> = {
	'too-large': 'pptx.collaboration.refused.tooLarge',
	malformed: 'pptx.collaboration.refused.malformed',
	'server-rejected': 'pptx.collaboration.refused.serverRejected',
	'server-full': 'pptx.collaboration.refused.serverFull',
};

/**
 * The toast that says why sharing stopped, when an update was refused (the collaboration session
 * controller's `refusal`). Every binding adds it to its notice stack through its usual path.
 */
export function collaborationRefusalToast(code: UpdateRefusalCode): CompatibilityWarningToast {
	return {
		id: COLLABORATION_REFUSED,
		code: COLLABORATION_REFUSED,
		severity: 'warning',
		messageKey: REFUSAL_MESSAGE_KEYS[code],
	};
}
