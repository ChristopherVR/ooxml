import { ChangeDetectionStrategy, Component, effect, input } from '@angular/core';

import { KeepAnnotationsDialogComponent } from '../viewer/keep-annotations-dialog.component';
import { PresentationOverlayComponent } from '../viewer/presentation-overlay.component';
import type { ViewerBuildingBlocks } from './viewer-building-blocks';

/**
 * The slide show block: the full-screen show over the blocks' deck, with the pen and the other
 * pointer tools, and the question about the ink at its end. It draws nothing until a show runs.
 * Start one with `blocks.startShow('beginning')`, F5 or Shift+F5.
 */
@Component({
	selector: 'pptx-building-blocks-show',
	standalone: true,
	changeDetection: ChangeDetectionStrategy.OnPush,
	imports: [KeepAnnotationsDialogComponent, PresentationOverlayComponent],
	host: { 'data-pptx-block': 'show' },
	template: `
		@let show = blocks().show;
		@let shell = blocks().shell;
		@let advanced = show.options.options().advanced;
		@if (show.mode.presenting()) {
			<pptx-presentation-overlay
				[slides]="show.slides()"
				[canvasSize]="shell.loader.canvasSize()"
				[mediaDataUrls]="shell.loader.mediaDataUrls()"
				[startIndex]="shell.activeSlideIndex()"
				[activeCustomShow]="show.customShows.activeCustomShow()"
				[authoredRange]="show.authoredRange()"
				[loopContinuously]="shell.loader.presentationProperties().loopContinuously ?? false"
				[showWithAnimation]="shell.loader.presentationProperties().showWithAnimation"
				[useTimings]="shell.loader.presentationProperties().advanceMode !== 'manual'"
				[subtitlesVisible]="show.mode.subtitlesVisible()"
				[endWithBlackSlide]="advanced.slideShowEndWithBlackSlide"
				[showMenuOnRightClick]="advanced.slideShowShowMenuOnRightClick"
				[showPopupToolbar]="advanced.slideShowShowPopupToolbar"
				[pixelateMosaicAnimation]="advanced.pixelateMosaicAnimation"
				[presenterViewAvailable]="false"
				(subtitlesChange)="show.mode.toggleSubtitles()"
				(indexChange)="show.mode.onPresentationIndexChange($event)"
				(annotationsExit)="show.mode.onPresentationAnnotationsExit($event)"
				(closed)="show.mode.closePresentation()"
				(customShowRequest)="show.runCustomShow($event.customShowId, $event.returnAfter)"
				(endOfShowChange)="show.endReached($event)"
			/>
		}
		<pptx-keep-annotations-dialog
			[open]="show.question() !== null"
			[annotationCount]="show.strokeCount()"
			[slideCount]="show.question()?.size ?? 0"
			(keep)="show.answer('keep')"
			(discard)="show.answer('discard')"
		/>
	`,
})
export class BuildingBlocksShowComponent {
	readonly blocks = input.required<ViewerBuildingBlocks>();

	constructor() {
		effect((onCleanup) => onCleanup(this.blocks().show.attach()));
	}
}
