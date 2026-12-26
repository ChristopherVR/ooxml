/**
 * Slide Show > Rehearse with Coach, shared by all five bindings. The dialogs, the hints during the
 * show, their texts and the engine load when it first starts (`coach/coach-session`).
 *
 * @module render/controller/coach-controller
 */
import type { CoachHostOptions } from 'ooxml-core/speech';

import type { LiveDocumentController } from './live-document-controller';
import { createShowSession, type ShowSessionHost } from './show-session';

export interface CoachHost extends ShowSessionHost {
	/** Slide Show > From Beginning. */
	startShow(): void;
	/** Tells which slide of the show is on screen, and when the show is over. */
	live: Pick<LiveDocumentController, 'runningShow'>;
	/** `customization.coach`. */
	options(): CoachHostOptions | undefined;
	locale(): string | undefined;
}

export interface CoachController {
	/** Opens the first dialog; nothing listens before the user starts the rehearsal there. */
	start(): void;
	/** The viewer is gone: the microphone is let go and nothing is reported. */
	dispose(): void;
}

export const createCoachController = (host: CoachHost): CoachController =>
	createShowSession<void, typeof import('../../coach/coach-session')>(
		host,
		'pptx.slideShow.rehearseCoach',
		() => host.options()?.enabled !== false,
		() => import('../../coach/coach-session'),
		(code, root, signal) => code.rehearseWithCoach(host, root, signal),
	);
