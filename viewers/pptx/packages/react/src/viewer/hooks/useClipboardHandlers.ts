import {
	buildElementClipboardPayload,
	cloneElementForPaste,
	copyElementsToSystemClipboard,
	duplicateSelection,
	noteCopySource,
} from 'ooxml-ui/pptx';
import type { ElementClipboardPayload } from 'ooxml-ui/pptx';
/**
 * useClipboardHandlers: Copy, cut, paste, duplicate, and delete handlers
 * extracted from useElementManipulation.
 *
 * Thin wrapper over the shared element-clipboard module
 * (`pptx-viewer-shared`, render/element-clipboard.ts), which owns the pure
 * payload building + paste cloning (fresh template-aware ids, cascade offset).
 */
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';
import { useRef } from 'react';

import { renderElementToRasterDataUrl } from '../utils/export-helpers';
import type { ClipboardHandlers } from './element-manipulation-types';
import { useCopiedElementsPaste } from './useCopiedElementsPaste';
import type { CopiedElementsPasteInput } from './useCopiedElementsPaste';
import type { EditorHistoryResult } from './useEditorHistory';
import type { ElementOperations } from './useElementOperations';

interface ClipboardInput extends CopiedElementsPasteInput {
	activeSlide: PptxSlide | undefined;
	activeSlideIndex: number;
	selectedElement: PptxElement | null;
	effectiveSelectedIds: string[];
	editTemplateMode: boolean;
	setClipboardPayload: (payload: ElementClipboardPayload) => void;
	ops: ElementOperations;
	history: EditorHistoryResult;
	/** Notified with the freshly-inserted clone after an ordinary paste. */
	onPasted?: (element: PptxElement) => void;
}

export function useClipboardHandlers(input: ClipboardInput): ClipboardHandlers {
	const {
		activeSlide,
		selectedElement,
		effectiveSelectedIds,
		editTemplateMode,
		setClipboardPayload,
		handlerRef,
		ops,
		history,
	} = input;

	const handleCopy = () => {
		if (!selectedElement) {
			return;
		}
		const payload = buildElementClipboardPayload(selectedElement, editTemplateMode);
		noteCopySource([payload.element], handlerRef?.current);
		setClipboardPayload(payload);
		// Other applications get a picture of the selection and its text (best effort).
		const ids = new Set(effectiveSelectedIds);
		const selected = activeSlide?.elements.filter((element) => ids.has(element.id)) ?? [];
		void copyElementsToSystemClipboard({
			elements: selected.length ? selected : [selectedElement],
			rasterize: (node) => renderElementToRasterDataUrl(node, 2).catch(() => null),
		});
	};

	const handleDelete = () => {
		const idsToDelete = effectiveSelectedIds;
		if (!idsToDelete.length || !activeSlide) {
			return;
		}
		const idSet = new Set(idsToDelete);
		// Route to whichever store is being edited: in edit-template mode the
		// selected ids are template elements in the template store; otherwise they
		// are normal slide elements. Template deletes persist via buildSaveSlides.
		ops.updateActiveElements((els) => els.filter((el) => !idSet.has(el.id)));
		ops.clearSelection();
		history.markDirty();
	};

	const handleCut = () => {
		handleCopy();
		handleDelete();
	};

	const insertClone = (source: PptxElement): PptxElement => {
		// In edit-template mode the clone is inserted into the template store, so
		// it keeps a template-prefixed id so later edits route to the same store.
		const clone = cloneElementForPaste(source, { intoTemplate: editTemplateMode });
		ops.updateActiveElements((els) => [...els, clone]);
		ops.applySelection(clone.id);
		history.markDirty();
		return clone;
	};

	const pasteClipboard = useCopiedElementsPaste(input);
	// A copy from another file is inserted later, into what is open then.
	const insertPasted = useRef<(element: PptxElement) => void>(() => undefined);
	insertPasted.current = (element) => {
		if (activeSlide) {
			input.onPasted?.(insertClone(element));
		}
	};
	const handlePaste = () => {
		void pasteClipboard((element) => insertPasted.current(element), 'keep-source-formatting');
	};

	const duplicateElements = (elementIds: readonly string[]): string[] => {
		if (!activeSlide) {
			return [];
		}
		const { copies, ids } = duplicateSelection(ops.activeElements, elementIds);
		if (copies.length === 0) {
			return [];
		}
		ops.updateActiveElements((els) => [...els, ...copies]);
		ops.applySelection(ids[0], ids);
		history.markDirty();
		return ids;
	};
	const handleDuplicate = () => {
		duplicateElements(effectiveSelectedIds);
	};

	return {
		handleCopy,
		handleCut,
		handlePaste,
		handleDuplicate,
		duplicateElements,
		handleDelete,
	};
}
