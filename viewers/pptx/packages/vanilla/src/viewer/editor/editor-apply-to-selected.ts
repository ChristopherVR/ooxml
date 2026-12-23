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
) => void;

/**
 * Whether an edit also reaches the rest of a multi-selection. The Format pane
 * turns it on around its handlers (see `EditActions.inFormatPane`); the ribbon
 * and every other caller edit the primary element only.
 */
export interface FormatFanOutScope {
	active: boolean;
}

export function createApplyToSelected(
	store: Store<ViewerState>,
	ops: EditorOps,
	scope: FormatFanOutScope = { active: false },
): ApplyToSelected {
	const apply: ApplyToSelected = (build) => {
		if (
			deferWhileComposing(
				() => store.get().selectedElementId,
				() => apply(build),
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
		if (Object.keys(patch).length === 0) {
			return;
		}
		// The text in the open editor, and only its selected part, not the text in the model.
		const formatted = liveTextFormatPatch(el, patch, snapshot);
		// Empty when the paragraphs it was for are gone.
		if (Object.keys(formatted).length === 0) {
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
		const others = scope.active
			? new Map(
					planFormatFanOut(
						el,
						patch,
						formatSelectionElements(el, state.selectedElementIds, active),
					).map((entry) => [entry.id, entry.patch]),
				)
			: new Map<string, Partial<PptxElement>>();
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
