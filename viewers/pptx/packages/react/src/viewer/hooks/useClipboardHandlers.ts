import {
	buildElementClipboardPayload,
	clipboardPayloadOf,
	copyElementsToSystemClipboard,
	duplicateSelection,
	elementsToCopy,
	noteCopySource,
	pasteCopies,
	pasteNewerCopy,
} from 'ooxml-ui/pptx';
import type { ElementClipboardPayload, PastedElement } from 'ooxml-ui/pptx';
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
	/** The element whose paste events the slide canvas listens to. */
	viewportRef?: React.RefObject<HTMLElement | null>;
	/** Notified with what an ordinary paste inserted. */
	onPasted?: (pasted: PastedElement[]) => void;
	/** Copied elements also go to viewers in other windows, and come from there. */
	betweenWindows?: boolean;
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
		// An object of the slide itself stays selectable while its template is edited.
		const selected = elementsToCopy(ops.activeElements, effectiveSelectedIds);
		const elements = selected.length ? selected : [selectedElement];
		const payload = buildElementClipboardPayload(elements, editTemplateMode);
		noteCopySource(payload.elements, handlerRef?.current, input.tableStyleMap);
		setClipboardPayload(payload);
		// Other applications get a picture of the selection and its text (best effort).
		void copyElementsToSystemClipboard({
			elements: payload.elements,
			betweenWindows: input.betweenWindows === true,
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

	const insertCopies = (elements: readonly PptxElement[]): PastedElement[] => {
		// In edit-template mode the clones are inserted into the template store, so
		// they keep template-prefixed ids so later edits route to the same store.
		const { inserted, pasted } = pasteCopies(elements, 'keep-source-formatting', {
			intoTemplate: editTemplateMode,
		});
		const ids = pasted.map(({ id }) => id);
		ops.updateActiveElements((els) => [...els, ...inserted]);
		ops.applySelection(ids[0], ids);
		history.markDirty();
		return pasted;
	};

	const pasteClipboard = useCopiedElementsPaste(input);
	// A copy from another file is inserted later, into what is open then.
	const insertPasted = useRef<(elements: readonly PptxElement[]) => void>(() => undefined);
	insertPasted.current = (elements) => {
		if (activeSlide) {
			const pasted = insertCopies(elements);
			input.onPasted?.(pasted);
		}
	};
	const pasteReceived = (elements: readonly PptxElement[]): void =>
		void pasteClipboard(
			(own) => insertPasted.current(own),
			'keep-source-formatting',
			clipboardPayloadOf(elements),
		);
	const handlePaste = () => {
		const { clipboardPayload, onNotice, viewportRef } = input;
		const pasteOwn = (): void =>
			void pasteClipboard((elements) => insertPasted.current(elements), 'keep-source-formatting');
		const isTaken = pasteNewerCopy(
			viewportRef?.current,
			clipboardPayload?.elements,
			pasteOwn,
			(toast) => onNotice?.(toast),
		);
		if (!isTaken) {
			pasteOwn();
		}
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
		pasteReceived,
		handleDuplicate,
		duplicateElements,
		handleDelete,
	};
}
