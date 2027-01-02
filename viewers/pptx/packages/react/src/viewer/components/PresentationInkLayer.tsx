/**
 * The ink of a show on a standalone `SlideCanvas` (`useViewerBuildingBlocks`): the drawing layer
 * over the slide, the show toolbar with the pen, the black or white screen, and the question
 * about the ink at the end of the show. `PowerPointViewer` draws the same parts around its own
 * show stage.
 */
import { PRESENT_TOOLBAR_CLASSES, slideShowChrome, toggleBlackboard } from 'ooxml-ui/pptx';
import React from 'react';

import type { UsePresentationAnnotationsResult } from '../hooks/usePresentationAnnotations.types';
import type { UsePresentationModeResult } from '../hooks/usePresentationMode';
import type { CanvasSize } from '../types';
import { KeepAnnotationsDialog } from './KeepAnnotationsDialog';
import { PresentationAnnotationOverlay } from './PresentationAnnotationOverlay';
import { PresentationAudienceEffects } from './PresentationAudienceEffects';
import { PresentationToolbar } from './PresentationToolbar';

/** What `useViewerBuildingBlocks` hands the canvas while a show runs. */
export interface PresentationInk {
	annotations: UsePresentationAnnotationsResult;
	presentation: UsePresentationModeResult;
	totalSlides: number;
	/** The show has ended with ink on its slides, and the question waits for its answer. */
	asking: boolean;
	onKeep: () => void;
	onDiscard: () => void;
	/** End the show; asks about the ink first. */
	onEndShow: () => void;
}

/** The ink and the laser, over the slide. It scales itself, so it goes beside the scaled stage. */
export function PresentationInkSurface({
	ink,
	canvasSize,
	scale,
	offset,
}: {
	ink: PresentationInk;
	canvasSize: CanvasSize;
	scale: number;
	/** Where the slide starts in the frame: the thickness of the rulers. */
	offset: number;
}): React.ReactElement | null {
	const { annotations, presentation } = ink;
	if (!annotations.inkMarkupVisible) {
		return null;
	}
	return (
		<div
			style={{
				position: 'absolute',
				left: offset,
				top: offset,
				width: canvasSize.width * scale,
				height: canvasSize.height * scale,
				pointerEvents: 'none',
			}}
		>
			<PresentationAnnotationOverlay
				canvasSize={canvasSize}
				editorScale={scale}
				presentationTool={
					slideShowChrome().inkInput && !ink.asking ? annotations.presentationTool : 'none'
				}
				blackout={presentation.presenterSnapshot.blackout}
				annotationStrokes={annotations.annotationStrokes}
				currentStroke={annotations.currentStroke}
				laserPosition={annotations.laserPosition}
				onPointerDown={annotations.handlePointerDown}
				onPointerMove={annotations.handlePointerMove}
				onPointerUp={annotations.handlePointerUp}
				onLaserMove={annotations.handleLaserMove}
				onLaserLeave={annotations.handleLaserLeave}
				onEraseAtPoint={annotations.eraseAtPoint}
			/>
		</div>
	);
}

/** The black or white screen, the show toolbar and the question about the ink. */
export function PresentationInkControls({ ink }: { ink: PresentationInk }): React.ReactElement {
	const { annotations, presentation } = ink;
	const { blackout } = presentation.presenterSnapshot;
	const visible = annotations.toolbarVisible;
	const onToggleBlackboard = (): void => {
		const next = toggleBlackboard(blackout, annotations.presentationTool);
		presentation.setPresenterBlackout(next.blackout);
		annotations.selectPresentationTool(next.tool);
	};
	const strokes = [...annotations.allSlideAnnotations.values()];
	return (
		<>
			<PresentationAudienceEffects snapshot={presentation.presenterSnapshot} hideCaption />
			{slideShowChrome().toolbar && !ink.asking && (
				<div
					className={PRESENT_TOOLBAR_CLASSES.wrapper}
					style={{ opacity: visible ? 1 : 0, pointerEvents: visible ? 'auto' : 'none' }}
					onMouseEnter={() => annotations.setToolbarVisible(true)}
				>
					<PresentationToolbar
						presentationTool={annotations.presentationTool}
						penColor={annotations.penColor}
						highlighterColor={annotations.highlighterColor}
						hasAnnotations={annotations.hasAnyAnnotations}
						hasSlideAnnotations={annotations.annotationStrokes.length > 0}
						onSetTool={annotations.setPresentationTool}
						onSetPenColor={annotations.setPenColor}
						onSetHighlighterColor={annotations.setHighlighterColor}
						onClearAnnotations={annotations.clearAnnotations}
						blackout={blackout}
						onToggleBlackboard={onToggleBlackboard}
						autoAdvance={presentation.autoAdvanceState}
						onToggleAutoAdvance={presentation.toggleAutoAdvance}
						currentSlideIndex={presentation.presentationSlideIndex}
						totalSlides={ink.totalSlides}
						onMovePresentationSlide={presentation.movePresentationSlide}
						presentationStartTime={presentation.presentationStartTime}
						onEndPresentation={ink.onEndShow}
					/>
				</div>
			)}
			<KeepAnnotationsDialog
				isOpen={ink.asking}
				annotationCount={strokes.reduce((sum, slide) => sum + slide.length, 0)}
				slideCount={strokes.length}
				onKeep={ink.onKeep}
				onDiscard={ink.onDiscard}
			/>
		</>
	);
}
