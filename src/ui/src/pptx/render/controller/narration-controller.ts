/**
 * Record > From Beginning and From Current Slide, shared by all five bindings: records the
 * microphone while the show runs and puts the sound on the slides. The dialogs, their texts and the
 * recorder load when it first starts (`narration/narration-session`).
 *
 * @module render/controller/narration-controller
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import type { CanvasSize } from '../../types';
import type { LiveDocumentController } from './live-document-controller';
import { createShowSession, type ShowSession, type ShowSessionHost } from './show-session';

export type NarrationStart = 'beginning' | 'current';

export interface NarrationHost extends ShowSessionHost {
	canvasSize(): CanvasSize;
	/** Whether the presentation may be changed. */
	canEdit(): boolean;
	/** Slide Show > From Beginning, or From Current Slide. */
	startShow(from: NarrationStart): void;
	/** Tells which slide of the show is on screen, and when the show is over. */
	live: Pick<LiveDocumentController, 'runningShow'>;
	/** Replace the slides in one undo step. */
	commitSlides(slides: PptxSlide[]): void;
	locale(): string | undefined;
}

/** Lets go of the microphone when the viewer is gone. */
export type NarrationController = ShowSession<NarrationStart>;

export const createNarrationController = (host: NarrationHost): NarrationController =>
	createShowSession<NarrationStart, typeof import('../../narration/narration-session')>(
		host,
		'pptx.ribbon.tab.record',
		() => host.canEdit(),
		() => import('../../narration/narration-session'),
		(code, root, signal, from) => code.recordNarration(host, root, from, signal),
	);
