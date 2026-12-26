/** live-show.ts: a running slide show and the live changes of its presentation. */
import { DestroyRef, inject } from '@angular/core';
import type { RunningShow, ShowDeckChange } from 'ooxml-ui/pptx';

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
