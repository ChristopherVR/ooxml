import {
	deferWhileComposing,
	draftIndents,
	elementWithDraft,
	formattedDraft,
	formatSelectionElements,
	inlineListBodyText,
	keepFormatChange,
	liveTextFormatPatch,
	planFormatFanOut,
	planTextPatchFanOut,
	updateTextSegmentStyle,
} from 'ooxml-ui/pptx';
import type { PptxElement } from 'pptx-viewer-core';
import { hasTextProperties } from 'pptx-viewer-core';

import type { Store, ViewerState } from '../state';
import { getActiveElements, replaceActiveElements } from './editor-active-elements';
import type { EditorOps } from './editor-operations';

/**
 * Shared "apply a formatting patch to the selected element, history-integrated"
 * helper used by every action-composer file (`editor-text-actions.ts`,
 * `editor-arrange-actions.ts`, ...). Extracted from `editor-edit-ops.ts` so
 * each action file can build its own small, focused handler set without
 * duplicating the push-history / no-op-guard boilerplate.
 */
export type ApplyToSelected = (
	build: (
		el: PptxElement,
		snapshot?: import('ooxml-ui/pptx').InlineTextEditSnapshot,
	) => Partial<PptxElement>,
	/** `text`: a text command, which formats the whole selection unless text is being typed. */
	reach?: 'text',
) => void;

/**
 * Whether an edit also reaches the rest of a multi-selection. The Format pane
 * turns it on around its handlers (see `EditActions.inFormatPane`). Elsewhere a
 * text command does too; every other caller edits the primary element only.
 */
export interface FormatFanOutScope {
	active: boolean;
}

export function createApplyToSelected(
	store: Store<ViewerState>,
	ops: EditorOps,
	scope: FormatFanOutScope = { active: false },
): ApplyToSelected {
	const apply: ApplyToSelected = (build, reach) => {
		if (
			deferWhileComposing(
				() => store.get().selectedElementId,
				() => apply(build, reach),
			)
		) {
			return;
		}
		const state = store.get();
		const id = state.selectedElementId;
		const el = ops.selectedElement(state);
		if (!state.editable || !id || !el) {
			return;
		}
		const live = ops.readInlineList?.();
		if (live?.kind === 'unsupported') {
			return;
		}
		const snapshot =
			live?.kind === 'supported' && live.snapshot.elementId === id ? live.snapshot : undefined;
		const current = snapshot ? elementWithDraft(el, snapshot) : el;
		let patch = build(current, snapshot);
		// Text in the case it has already is left as it is, but the rest of the selection may not be.
		if (Object.keys(patch).length === 0 && reach !== 'text') {
			return;
		}
		// The text in the open editor, and only its selected part, not the text in the model.
		const formatted = liveTextFormatPatch(el, patch, snapshot);
		// Empty when the paragraphs it was for are gone.
		if (formatted !== patch && Object.keys(formatted).length === 0) {
			return;
		}
		const rebuilt = formatted !== patch;
		patch = formatted;
		if (
			snapshot &&
			hasTextProperties(current) &&
			('textStyle' in patch || 'textSegments' in patch)
		) {
			const changes = Object.fromEntries(
				Object.entries(patch.textStyle ?? {}).filter(
					([key, value]) => value !== current.textStyle?.[key as keyof typeof current.textStyle],
				),
			);
			const segments = ('textSegments' in patch ? patch.textSegments : snapshot.textSegments)?.map(
				(segment) => (rebuilt ? segment : updateTextSegmentStyle(segment, changes)),
			);
			const text = inlineListBodyText(segments);
			const draft = formattedDraft(snapshot, { ...patch, textSegments: segments });
			if (text !== snapshot.text) {
				ops.cancelInlineList?.();
			} else if (!ops.formatInlineList?.(draft)) {
				return;
			}
			patch = keepFormatChange(patch, {
				...patch,
				text,
				textSegments: segments,
				...draftIndents(draft),
			} as Partial<PptxElement>);
		}
		const active = getActiveElements(state);
		const plan = scope.active
			? planFormatFanOut
			: reach === 'text'
				? planTextPatchFanOut
				: undefined;
		const others = new Map(
			plan?.(el, patch, formatSelectionElements(el, state.selectedElementIds, active)).map(
				(entry) => [entry.id, entry.patch],
			),
		);
		if (Object.keys(patch).length === 0 && others.size === 0) {
			return;
		}
		ops.pushHistory();
		store.set(
			replaceActiveElements(
				state,
				active.map((element) =>
					element.id === id
						? ({ ...element, ...patch } as PptxElement)
						: others.has(element.id)
							? ({ ...element, ...others.get(element.id) } as PptxElement)
							: element,
				),
			),
		);
		ops.commitChange();
	};
	return apply;
}
