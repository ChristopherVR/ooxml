import type { CopyDeck, SlidePasteRequest } from 'ooxml-ui/pptx';
import { isPanelVisible } from 'ooxml-ui/pptx';
/**
 * ViewerOverlays: Shortcut, Accessibility, and Slide Sorter overlay panels.
 *
 * Consolidates the three overlay panels that render on top of the viewer
 * so the main orchestrator component stays lean.
 */
import type { PptxElement, PptxSlide } from 'pptx-viewer-core';

import type { AccessibilityIssue, CanvasSize, SlideSectionGroup } from '../types';
import { AccessibilityPanel } from './AccessibilityPanel';
import { NotesPageView } from './NotesPageView';
import type { NotesPageViewProps } from './NotesPageView';
import { OutlineViewOverlay } from './OutlineViewOverlay';
import { ReadingViewOverlay } from './ReadingViewOverlay';
import { ShortcutPanel } from './ShortcutPanel';
import { SlideSorterOverlay } from './SlideSorterOverlay';
import { useViewerCustomizationContext } from './viewer-customization-context';

/* ------------------------------------------------------------------ */
/*  Props                                                             */
/* ------------------------------------------------------------------ */

export interface ViewerOverlaysProps {
	isShortcutHelpOpen: boolean;
	isAccessibilityPanelOpen: boolean;
	showSlideSorter: boolean;
	/** PowerPoint's Reading View: the deck full-window, editor chrome minimised. */
	showReadingView: boolean;
	/** PowerPoint's Outline view: the deck as editable indented text. */
	showOutlineView: boolean;
	/** View > Notes Page: what it shows beyond the deck's slides, or `false` while it is closed. */
	notesPage:
		| false
		| Omit<NotesPageViewProps['state'], 'slides' | 'slideIndex' | 'canvasSize' | 'canEdit'>;
	/** Master/layout elements drawn beneath the slide's own, in Reading View. */
	templateElements: PptxElement[];
	templateElementsBySlideId?: Record<string, PptxElement[]>;
	accessibilityIssues: AccessibilityIssue[];
	slides: PptxSlide[];
	activeSlideIndex: number;
	canvasSize: CanvasSize;
	canEdit: boolean;
	sectionGroups: SlideSectionGroup[];
	onCloseShortcuts: () => void;
	onCloseAccessibility: () => void;
	onSelectSlide: (i: number) => void;
	onMoveSlide: (fromIndex: number, toIndex: number) => void;
	onDeleteSlides: (indexes: number[]) => void;
	onDuplicateSlides: (indexes: number[]) => void;
	onPasteSlides: (request: SlidePasteRequest) => void;
	onCopySystemSlides?: (indexes: number[]) => Promise<void>;
	/** False when the host switched copying off (`capabilities.copy`). */
	canCopy?: boolean | undefined;
	/** The open file, for what the slide sorter copied. */
	getDeck?: (() => CopyDeck | null) | undefined;
	onPasteSystemSlides?: (insertAt: number) => Promise<void>;
	onToggleHideSlides: (indexes: number[]) => void;
	onCloseSorter: () => void;
	/** Receives the slide the reader ended Reading View on. */
	onCloseReadingView: (slideIndex: number) => void;
	onCloseOutlineView: () => void;
	onCloseNotesPage: () => void;
	onUpdateNotes: NotesPageViewProps['onUpdateNotes'];
	onUpdateNotesShapes: NotesPageViewProps['onUpdateNotesShapes'];
	/** Applies an outline edit to the deck, through the viewer's own history. */
	setSlides: (slides: PptxSlide[]) => void;
	setActiveSlideIndex: (index: number) => void;
	bumpHistory: () => void;
	/** Whether reduced motion mode is active. */
	reducedMotion?: boolean;
	/** Toggle reduced motion mode on/off. */
	onToggleReducedMotion?: () => void;
}

/* ------------------------------------------------------------------ */
/*  Component                                                         */
/* ------------------------------------------------------------------ */

export function ViewerOverlays({
	isShortcutHelpOpen,
	isAccessibilityPanelOpen,
	showSlideSorter,
	showReadingView,
	showOutlineView,
	notesPage,
	templateElements,
	templateElementsBySlideId,
	accessibilityIssues,
	slides,
	activeSlideIndex,
	canvasSize,
	canEdit,
	sectionGroups,
	onCloseShortcuts,
	onCloseAccessibility,
	onSelectSlide,
	onMoveSlide,
	onDeleteSlides,
	onDuplicateSlides,
	onPasteSlides,
	onCopySystemSlides,
	canCopy,
	getDeck,
	onPasteSystemSlides,
	onToggleHideSlides,
	onCloseSorter,
	onCloseReadingView,
	onCloseOutlineView,
	onCloseNotesPage,
	onUpdateNotes,
	onUpdateNotesShapes,
	setSlides,
	setActiveSlideIndex,
	bumpHistory,
	reducedMotion,
	onToggleReducedMotion,
}: ViewerOverlaysProps): React.ReactElement | null {
	const customization = useViewerCustomizationContext();
	const hasOverlay =
		isShortcutHelpOpen ||
		isAccessibilityPanelOpen ||
		showSlideSorter ||
		showReadingView ||
		showOutlineView ||
		notesPage;
	if (!hasOverlay) {
		return null;
	}

	return (
		<>
			{isShortcutHelpOpen && (
				<ShortcutPanel isOpen={isShortcutHelpOpen} onClose={onCloseShortcuts} />
			)}
			{isAccessibilityPanelOpen && isPanelVisible(customization, 'accessibilityPane') && (
				<AccessibilityPanel
					isOpen={isAccessibilityPanelOpen}
					issues={accessibilityIssues}
					onClose={onCloseAccessibility}
					reducedMotion={reducedMotion}
					onToggleReducedMotion={onToggleReducedMotion}
				/>
			)}
			{showSlideSorter && (
				<SlideSorterOverlay
					slides={slides}
					templateElementsBySlideId={templateElementsBySlideId}
					getDeck={getDeck}
					activeSlideIndex={activeSlideIndex}
					canvasSize={canvasSize}
					canEdit={canEdit}
					sectionGroups={sectionGroups}
					onSelectSlide={onSelectSlide}
					onMoveSlide={onMoveSlide}
					onDeleteSlides={onDeleteSlides}
					onDuplicateSlides={onDuplicateSlides}
					onPasteSlides={onPasteSlides}
					onCopySystemSlides={onCopySystemSlides}
					canCopy={canCopy}
					onPasteSystemSlides={onPasteSystemSlides}
					onToggleHideSlides={onToggleHideSlides}
					onClose={onCloseSorter}
				/>
			)}
			{showReadingView && (
				<ReadingViewOverlay
					slides={slides}
					templateElements={templateElements}
					canvasSize={canvasSize}
					activeSlideIndex={activeSlideIndex}
					onExit={onCloseReadingView}
				/>
			)}
			{showOutlineView && (
				<OutlineViewOverlay
					slides={slides}
					canvasSize={canvasSize}
					canEdit={canEdit}
					setSlides={setSlides}
					setActiveSlideIndex={setActiveSlideIndex}
					bumpHistory={bumpHistory}
					onClose={onCloseOutlineView}
				/>
			)}
			{notesPage && (
				<NotesPageView
					state={{
						...notesPage,
						slides,
						slideIndex: activeSlideIndex,
						canvasSize,
						templateElementsBySlideId,
						canEdit,
					}}
					onUpdateNotes={onUpdateNotes}
					onUpdateNotesShapes={onUpdateNotesShapes}
					onSelectSlide={setActiveSlideIndex}
					onClose={onCloseNotesPage}
				/>
			)}
		</>
	);
}
