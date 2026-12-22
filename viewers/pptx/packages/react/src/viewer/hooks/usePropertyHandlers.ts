import { mergeSlidePatch, mergeSlideTransition, notesSlideIndex } from 'ooxml-ui/pptx';
import type {
	PptxElement,
	PptxSlide,
	PptxSlideTransition,
	PptxPresentationProperties,
	PptxCoreProperties,
	PptxAppProperties,
	PptxCustomProperty,
	TextSegment,
} from 'pptx-viewer-core';
import { PptxHandler } from 'pptx-viewer-core';
/**
 * usePropertyHandlers: Handlers for notes, slide props, presentation
 * properties (core / app / custom), version history, and compare.
 */
import { useState, useCallback, useMemo } from 'react';

import type { CanvasSize } from '../types';
import { comparePresentation } from '../utils/compare';
import type { CompareResult } from '../utils/compare';
import type { EditorHistoryResult } from './useEditorHistory';
import type { ElementOperations } from './useElementOperations';
import {
	collectUsedFonts,
	applyAcceptSlide,
	applyAcceptAllSlides,
} from './usePropertyHandlers-helpers';

export interface UsePropertyHandlersInput {
	slides: PptxSlide[];
	activeSlideIndex: number;
	canvasSize: CanvasSize;
	/** Opens a version from Version History. */
	setContent: (content: Uint8Array) => void;
	setPresentationProperties: React.Dispatch<React.SetStateAction<PptxPresentationProperties>>;
	setCoreProperties: React.Dispatch<React.SetStateAction<PptxCoreProperties | null>>;
	setAppProperties: React.Dispatch<React.SetStateAction<PptxAppProperties | null>>;
	setCustomProperties: React.Dispatch<React.SetStateAction<PptxCustomProperty[]>>;
	setSlides: React.Dispatch<React.SetStateAction<PptxSlide[]>>;
	setIsDirty: React.Dispatch<React.SetStateAction<boolean>>;
	ops: ElementOperations;
	history: EditorHistoryResult;
	/** The host's `onPropertiesChange`: the fields a document-properties edit changed. */
	onPropertiesChange?: ((updates: Partial<PptxCoreProperties>) => void) | undefined;
	/** The host's `onNotesUpdate`: the new speaker-notes text of the active slide. */
	onNotesUpdate?: ((notes: string) => void) | undefined;
	/** Whether a deck opened for Compare may reference linked http(s) content (default off). */
	allowExternalImages?: boolean;
}

export interface PropertyHandlersResult {
	/** `slide`: the index or id of the slide the notes belong to, else the active one. */
	handleUpdateNotes: (text: string, segments?: TextSegment[], slide?: number | string) => void;
	/** The objects on one slide's notes page, as View > Notes Page left them. */
	handleUpdateNotesShapes: (slideIndex: number, notesShapes: PptxElement[]) => void;
	handleUpdateSlide: (updates: Partial<PptxSlide>) => void;
	handleUpdateTransition: (updates: Partial<PptxSlideTransition>) => void;
	handleUpdatePresentationProperties: (updates: Partial<PptxPresentationProperties>) => void;
	handleUpdateCoreProperties: (updates: Partial<PptxCoreProperties>) => void;
	handleUpdateAppProperties: (updates: Partial<PptxAppProperties>) => void;
	handleUpdateCustomProperties: (next: PptxCustomProperty[]) => void;
	handleRestoreVersion: (versionData: Uint8Array) => void;
	handleCompare: () => Promise<void>;
	handleAcceptSlide: (di: number) => void;
	handleRejectSlide: (di: number) => void;
	handleAcceptAllSlides: () => void;
	isVersionHistoryOpen: boolean;
	setIsVersionHistoryOpen: React.Dispatch<React.SetStateAction<boolean>>;
	isComparePanelOpen: boolean;
	setIsComparePanelOpen: React.Dispatch<React.SetStateAction<boolean>>;
	compareResult: CompareResult | null;
	usedFontFamilies: string[];
}

export function usePropertyHandlers(input: UsePropertyHandlersInput): PropertyHandlersResult {
	const {
		allowExternalImages,
		slides,
		activeSlideIndex,
		canvasSize,
		setContent,
		setPresentationProperties,
		setCoreProperties,
		setAppProperties,
		setCustomProperties,
		setSlides,
		setIsDirty,
		ops,
		history,
		onPropertiesChange,
		onNotesUpdate,
	} = input;

	const [isVersionHistoryOpen, setIsVersionHistoryOpen] = useState(false);
	const [isComparePanelOpen, setIsComparePanelOpen] = useState(false);
	const [compareResult, setCompareResult] = useState<CompareResult | null>(null);

	const handleUpdateNotes = (text: string, segments?: TextSegment[], slide?: number | string) => {
		// The slide they were typed on is gone (a co-author deleted it).
		if (notesSlideIndex(slides, slide, activeSlideIndex) < 0) {
			return;
		}
		ops.updateSlides((prev) => {
			// Found again here: slides may have moved since this handler was made.
			const index = notesSlideIndex(prev, slide, activeSlideIndex);
			return prev.map((s, i) =>
				i === index
					? {
							...s,
							notes: text,
							notesSegments: segments && segments.length > 0 ? segments : s.notesSegments,
						}
					: s,
			);
		});
		history.markDirty();
		onNotesUpdate?.(text);
	};

	const handleUpdateNotesShapes = (slideIndex: number, notesShapes: PptxElement[]) => {
		ops.updateSlides((prev) => prev.map((s, i) => (i === slideIndex ? { ...s, notesShapes } : s)));
		history.markDirty();
	};

	const handleUpdateSlide = (updates: Partial<PptxSlide>) => {
		ops.updateSlides((prev) =>
			prev.map((s, i) => (i === activeSlideIndex ? mergeSlidePatch(s, updates) : s)),
		);
		history.markDirty();
	};

	const handleUpdateTransition = (updates: Partial<PptxSlideTransition>) => {
		ops.updateSlides((prev) =>
			prev.map((slide, index) =>
				index === activeSlideIndex
					? { ...slide, transition: mergeSlideTransition(slide.transition, updates) }
					: slide,
			),
		);
		history.markDirty();
	};

	const handleUpdatePresentationProperties = (updates: Partial<PptxPresentationProperties>) => {
		setPresentationProperties((prev) => ({ ...prev, ...updates }));
		history.markDirty();
	};

	const handleUpdateCoreProperties = (updates: Partial<PptxCoreProperties>) => {
		setCoreProperties((prev) => ({ ...prev, ...updates }));
		history.markDirty();
		onPropertiesChange?.(updates);
	};

	const handleUpdateAppProperties = (updates: Partial<PptxAppProperties>) => {
		setAppProperties((prev) => ({ ...prev, ...updates }));
		history.markDirty();
	};

	const handleUpdateCustomProperties = (next: PptxCustomProperty[]) => {
		setCustomProperties(next);
		history.markDirty();
	};

	const handleRestoreVersion = useCallback(
		(versionData: Uint8Array) => {
			setContent(versionData);
		},
		[setContent],
	);

	const handleCompare = useCallback(async () => {
		const fileInput = document.createElement('input');
		fileInput.type = 'file';
		fileInput.accept = '.pptx';
		fileInput.onchange = async () => {
			const file = fileInput.files?.[0];
			if (!file) {
				return;
			}
			try {
				const ab = await file.arrayBuffer();
				const h = new PptxHandler();
				const other = await h.load(ab, { allowExternalImages: allowExternalImages === true });
				if (!other) {
					return;
				}
				const cur = {
					slides,
					width: canvasSize.width,
					height: canvasSize.height,
				};
				setCompareResult(comparePresentation(cur, other));
				setIsComparePanelOpen(true);
			} catch (err) {
				console.warn('Compare failed:', err);
			}
		};
		fileInput.click();
	}, [slides, canvasSize.width, canvasSize.height, allowExternalImages]);

	const handleAcceptSlide = useCallback(
		(di: number) => {
			if (!compareResult) {
				return;
			}
			const diff = compareResult.diffs[di];
			if (!diff || diff.status === 'unchanged') {
				return;
			}
			setSlides((prev) => applyAcceptSlide(prev, diff));
			setIsDirty(true);
		},
		[compareResult, setSlides, setIsDirty],
	);

	const handleRejectSlide = useCallback((_di: number) => {
		/* keep current */
	}, []);

	const handleAcceptAllSlides = useCallback(() => {
		if (!compareResult) {
			return;
		}
		setSlides((prev) => applyAcceptAllSlides(prev, compareResult));
		setIsDirty(true);
	}, [compareResult, setSlides, setIsDirty]);

	const usedFontFamilies = useMemo(() => collectUsedFonts(slides), [slides]);

	return {
		handleUpdateNotes,
		handleUpdateNotesShapes,
		handleUpdateSlide,
		handleUpdateTransition,
		handleUpdatePresentationProperties,
		handleUpdateCoreProperties,
		handleUpdateAppProperties,
		handleUpdateCustomProperties,
		handleRestoreVersion,
		handleCompare,
		handleAcceptSlide,
		handleRejectSlide,
		handleAcceptAllSlides,
		isVersionHistoryOpen,
		setIsVersionHistoryOpen,
		isComparePanelOpen,
		setIsComparePanelOpen,
		compareResult,
		usedFontFamilies,
	};
}
