import {
	applyListStyleUpdate,
	applyTextStyleUpdate,
	applyActiveInlineListFormatting,
	areHeldParagraphsLost,
	buildInlineListStylePatch,
	deferWhileComposing,
	draftIndents,
	elementWithDraft,
	formatEditPatch,
	formattedDraft,
	getInlineEditorSelectionResult,
	heldParagraphs,
	inlineListBodyText,
	liveTextFormatPatch,
	planTextCaseFanOut,
	planTextCommandFanOut,
	planTextPatchFanOut,
	readLiveTextSelection,
	showLiveText,
	transformInlineListCase,
	remapTextToSegments,
	toggleSelectionBullets,
} from 'ooxml-ui/pptx';
import type { FormatFanOutEntry } from 'ooxml-ui/pptx';
import { hasTextProperties } from 'pptx-viewer-core';
import type { PptxElement, TextSegment, TextStyle } from 'pptx-viewer-core';
import { useCallback, useRef } from 'react';
import { flushSync } from 'react-dom';

import { setPendingSelectionRestore } from '../utils/inline-selection-utils';
import type { InlineTextSelection } from '../utils/inline-selection-utils';
import { applyCaseTransformToSegments, transformTextCase } from '../utils/text-case-transform';
import type { ChangeCaseMode } from '../utils/text-case-transform';
import type { ElementOperations, UseElementOperationsInput } from './useElementOperations';

type TextOperationsInput = Pick<
	UseElementOperationsInput,
	| 'selectedElement'
	| 'inlineEditingElementId'
	| 'inlineEditingText'
	| 'inlineEditingSnapshotRef'
	| 'setInlineEditingElementId'
	| 'listConversionScope'
	| 'selectedElements'
> & {
	updateSelectedElement: (updates: Partial<PptxElement>) => void;
	updateElementsById?: ElementOperations['updateElementsById'];
};

/** Show runs whose characters a command changed, and tell the editor's owner the new text. */
function showRewrittenText(element: PptxElement, selection: InlineTextSelection | null): void {
	showLiveText(element, selection);
	document
		.querySelector('[data-inline-editor]')
		?.dispatchEvent(new InputEvent('input', { bubbles: true }));
}

/** Text commands reconcile the current native draft before writing the model. */
export function useTextElementOperations(input: TextOperationsInput) {
	const {
		selectedElement,
		inlineEditingElementId,
		inlineEditingText,
		inlineEditingSnapshotRef,
		setInlineEditingElementId,
		updateSelectedElement,
		updateElementsById,
		selectedElements,
		listConversionScope,
	} = input;

	/**
	 * `selectedElement.textSegments`, reconciled with the live DOM text when
	 * `selectedElement` is the one currently being inline-edited. Uses the
	 * SAME remap the blur/commit path uses (`remapTextToSegments`), so a
	 * mid-edit toolbar style click computes its selection range and writes
	 * its update against what is actually on screen, not a stale pre-keystroke
	 * snapshot. See `inlineEditingElementId`/`inlineEditingText` above.
	 */
	const liveTextSegments = useCallback((): TextSegment[] | undefined => {
		if (!selectedElement || !hasTextProperties(selectedElement)) {
			return undefined;
		}
		if (selectedElement.id !== inlineEditingElementId) {
			return selectedElement.textSegments;
		}
		const snapshot = inlineEditingSnapshotRef?.current;
		if (
			snapshot?.elementId === selectedElement.id &&
			snapshot.text === inlineEditingText &&
			snapshot.textSegments
		) {
			return snapshot.textSegments;
		}
		return remapTextToSegments(
			inlineEditingText,
			selectedElement.textSegments,
			selectedElement.textStyle,
		);
	}, [selectedElement, inlineEditingElementId, inlineEditingText, inlineEditingSnapshotRef]);

	/**
	 * Write a command's patch of the primary element together with `others`, what the command does to
	 * the rest of the selection: one write, so a master or layout keeps all of it, and one undo step.
	 */
	const updateSelection = useCallback(
		(patch: Partial<PptxElement>, others: readonly FormatFanOutEntry[]) => {
			if (!selectedElement || !updateElementsById || others.length === 0) {
				updateSelectedElement(patch);
				return;
			}
			updateElementsById([{ id: selectedElement.id, patch }, ...others]);
		},
		[selectedElement, updateElementsById, updateSelectedElement],
	);

	const latestStyleUpdate = useRef<((updates: Partial<TextStyle>) => void) | undefined>(undefined);
	const latestBulletToggle = useRef<((kind: 'bullet' | 'numbered') => void) | undefined>(undefined);
	const latestSelectedId = useRef<string | undefined>(undefined);
	const updateSelectedTextStyle = useCallback(
		(updates: Partial<TextStyle>) => {
			// Held formats run one after another; each needs the element the one before it rendered.
			const held = () => flushSync(() => latestStyleUpdate.current?.(updates));
			if (deferWhileComposing(() => latestSelectedId.current, held)) {
				return;
			}
			if (!selectedElement || !hasTextProperties(selectedElement)) {
				return;
			}

			const others = () => planTextCommandFanOut(selectedElement, updates, selectedElements ?? []);
			const isLiveEditing = selectedElement.id === inlineEditingElementId;
			let currentSegments = liveTextSegments();
			const selectionResult = getInlineEditorSelectionResult(currentSegments, {
				preserveCaret: updates.listType !== undefined,
			});
			if (
				selectionResult.kind === 'unsupported' ||
				(selectionResult.snapshot &&
					(!isLiveEditing || selectionResult.snapshot.elementId !== selectedElement.id))
			) {
				return;
			}
			currentSegments = selectionResult.snapshot?.textSegments ?? currentSegments;
			const inlineSel = selectionResult.selection;
			if (
				(isLiveEditing ||
					heldParagraphs(selectedElement) ||
					areHeldParagraphsLost(selectedElement)) &&
				!selectionResult.snapshot &&
				updates.listType === undefined
			) {
				// The plain editor owns its DOM: the shared helper reads the typed text and the selection
				// from it and redraws it, as in the other bindings. It also finds the paragraphs that were
				// being edited before a click into the Format pane.
				const whole = formatEditPatch(selectedElement, { textStyle: updates });
				const live = liveTextFormatPatch(selectedElement, whole);
				if (live !== whole) {
					// Empty when the paragraphs it was for are gone.
					if (Object.keys(live).length > 0) {
						updateSelection(live, others());
					}
					return;
				}
			}
			if (selectionResult.snapshot) {
				const draft = selectionResult.snapshot;
				const patch = buildInlineListStylePatch(
					elementWithDraft(selectedElement, draft),
					updates,
					inlineSel,
					{ listConversionScope },
				);
				if (!patch || !('textSegments' in patch)) {
					return;
				}
				const formatted = applyActiveInlineListFormatting(formattedDraft(draft, patch));
				if (formatted?.kind !== 'supported') {
					return;
				}
				updateSelectedElement({
					...patch,
					text: draft.text,
					textSegments: formatted.snapshot.textSegments,
				} as Partial<PptxElement>);
				return;
			}
			if (updates.listType) {
				const result = applyListStyleUpdate(
					{ ...selectedElement, textSegments: currentSegments },
					updates,
					inlineSel,
					{ listConversionScope },
				);
				setPendingSelectionRestore(result.selection);
				updateSelection(
					{ ...result.patch, ...(isLiveEditing ? { text: inlineEditingText } : {}) },
					others(),
				);
				return;
			}
			const { patch, newSelection } = applyTextStyleUpdate(
				selectedElement,
				updates,
				inlineSel,
				currentSegments,
			);
			if (newSelection) {
				setPendingSelectionRestore(newSelection);
			}
			updateSelection(
				{
					...patch,
					...(isLiveEditing ? { text: inlineEditingText } : {}),
				} as Partial<PptxElement>,
				others(),
			);
		},
		[
			selectedElement,
			updateSelectedElement,
			updateSelection,
			selectedElements,
			inlineEditingElementId,
			inlineEditingText,
			liveTextSegments,
			listConversionScope,
		],
	);

	latestStyleUpdate.current = updateSelectedTextStyle;
	latestSelectedId.current = selectedElement?.id;

	const toggleSelectedBullets = useCallback(
		(kind: 'bullet' | 'numbered') => {
			const held = () => flushSync(() => latestBulletToggle.current?.(kind));
			if (deferWhileComposing(() => latestSelectedId.current, held)) {
				return;
			}
			if (!selectedElement || !hasTextProperties(selectedElement)) {
				return;
			}
			const currentSegments = liveTextSegments();
			const result = getInlineEditorSelectionResult(currentSegments, { preserveCaret: true });
			if (
				result.kind === 'unsupported' ||
				(result.snapshot &&
					(selectedElement.id !== inlineEditingElementId ||
						result.snapshot.elementId !== selectedElement.id))
			) {
				return;
			}
			const draft = result.snapshot;
			const { patch, newSelection } = toggleSelectionBullets(
				selectedElement,
				kind,
				result.selection,
				draft?.textSegments ?? currentSegments,
				{ listConversionScope },
			);
			if (draft) {
				if (!('textSegments' in patch) || !patch.textSegments) {
					return;
				}
				const formatted = applyActiveInlineListFormatting(formattedDraft(draft, patch));
				if (formatted?.kind !== 'supported') {
					return;
				}
				updateSelectedElement({
					...draftIndents(draft),
					...patch,
					text: draft.text,
					textSegments: formatted.snapshot.textSegments,
				} as Partial<PptxElement>);
				return;
			}
			if (newSelection) {
				setPendingSelectionRestore(newSelection);
			}
			updateSelection(
				{
					...patch,
					...(selectedElement.id === inlineEditingElementId ? { text: inlineEditingText } : {}),
				} as Partial<PptxElement>,
				planTextPatchFanOut(selectedElement, patch, selectedElements ?? []),
			);
		},
		[
			selectedElement,
			selectedElements,
			liveTextSegments,
			updateSelectedElement,
			updateSelection,
			inlineEditingElementId,
			inlineEditingText,
			listConversionScope,
		],
	);

	latestBulletToggle.current = toggleSelectedBullets;

	const updateSelectedTextCase = useCallback(
		(mode: ChangeCaseMode) => {
			if (!selectedElement || !hasTextProperties(selectedElement)) {
				return;
			}

			const isLiveEditing = selectedElement.id === inlineEditingElementId;
			let currentSegments = liveTextSegments();
			const selectionResult = getInlineEditorSelectionResult(currentSegments);
			if (
				selectionResult.kind === 'unsupported' ||
				(selectionResult.snapshot &&
					(!isLiveEditing || selectionResult.snapshot.elementId !== selectedElement.id))
			) {
				return;
			}
			currentSegments = selectionResult.snapshot?.textSegments ?? currentSegments;
			const inlineSel =
				(isLiveEditing && !selectionResult.snapshot
					? readLiveTextSelection(currentSegments)
					: undefined) ?? selectionResult.selection;
			if (selectionResult.snapshot) {
				const next = transformInlineListCase(selectionResult.snapshot, inlineSel, mode);
				if (next !== selectionResult.snapshot) {
					setInlineEditingElementId(null);
					updateSelectedElement({
						text: next.text,
						textSegments: next.textSegments,
						...draftIndents(next),
					} as Partial<PptxElement>);
				}
				return;
			}
			if (inlineSel && currentSegments) {
				const newSegments = applyCaseTransformToSegments(currentSegments, inlineSel, mode);
				const text = isLiveEditing ? inlineListBodyText(newSegments) : undefined;
				const patch = { textSegments: newSegments, ...(text === undefined ? {} : { text }) };
				if (isLiveEditing) {
					showRewrittenText({ ...selectedElement, ...patch } as PptxElement, inlineSel);
				}
				updateSelectedElement(patch as Partial<PptxElement>);
				return;
			}

			// No inline selection: transform the entire element's text.
			const updates: Partial<PptxElement> = {};
			if (currentSegments && currentSegments.length > 0) {
				(updates as { textSegments?: unknown }).textSegments = applyCaseTransformToSegments(
					currentSegments,
					null,
					mode,
				);
			}
			const baseText = isLiveEditing ? inlineEditingText : selectedElement.text;
			if (typeof baseText === 'string') {
				(updates as { text?: string }).text = transformTextCase(baseText, mode);
			}
			if (isLiveEditing) {
				showRewrittenText({ ...selectedElement, ...updates } as PptxElement, null);
			}
			updateSelection(updates, planTextCaseFanOut(selectedElement, mode, selectedElements ?? []));
		},
		[
			selectedElement,
			selectedElements,
			updateSelectedElement,
			updateSelection,
			inlineEditingElementId,
			inlineEditingText,
			liveTextSegments,
			setInlineEditingElementId,
		],
	);

	return { updateSelectedTextStyle, updateSelectedTextCase, toggleSelectedBullets };
}
