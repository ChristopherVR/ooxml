/** live-show.ts: a running slide show and the live changes of its presentation. */
import { DestroyRef, inject } from '@angular/core';
import { continuesAutoAdvance, continuesPlayback } from 'ooxml-ui/pptx';
import type { RunningShow, ShowDeckChange } from 'ooxml-ui/pptx';
import type { PptxSlide } from 'pptx-viewer-core';

import { LiveDocumentService } from './live-document.service';
import { PresenterWindowService } from './presenter-window.service';

export interface FollowedShow extends Omit<RunningShow, 'changing'> {
	/** What this display itself keeps per slide goes along with the slides. */
	changing?(change: ShowDeckChange): void;
}

/**
 * Keep Slides Updated: tells the live changes of the presentation about the slide show that a
 * component draws, for as long as it does. Call it from the constructor of that component.
 */
export function followLiveShow(show: FollowedShow): void {
	const presenterWindow = inject(PresenterWindowService);
	const end = inject(LiveDocumentService, { optional: true })?.controller.startShow({
		...show,
		changing(change) {
			presenterWindow.deckChanged(change.before, change.now);
			show.changing?.(change);
		},
	});
	if (end) {
		inject(DestroyRef).onDestroy(end);
	}
}

const CONTINUES = { playback: continuesPlayback, autoAdvance: continuesAutoAdvance };

/**
 * For an effect that starts something with the slide: answers whether the live changes only gave
 * that slide other content, so that it goes on. `settings` are the other values it starts with.
 */
export function slideContinuity(
	what: keyof typeof CONTINUES,
): (slide: PptxSlide | undefined, ...settings: unknown[]) => boolean {
	let last: { slide: PptxSlide | undefined; settings: unknown[] } | undefined;
	return (slide, ...settings) => {
		const old = last;
		last = { slide, settings };
		return (
			old !== undefined &&
			old.slide !== slide &&
			settings.every((value, index) => value === old.settings[index]) &&
			CONTINUES[what](old.slide, slide)
		);
	};
}
