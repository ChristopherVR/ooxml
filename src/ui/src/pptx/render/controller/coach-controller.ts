/**
 * Slide Show > Rehearse with Coach, shared by all five bindings. The dialogs, the hints during the
 * show, their texts and the engine load when it first starts (`coach/coach-session`).
 *
 * @module render/controller/coach-controller
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { CoachHostOptions } from 'ooxml-core/speech';

import { loadForCommand } from '../../on-demand-loader';
import type { LiveDocumentController } from './live-document-controller';

export interface CoachHost {
	/** The viewer's root element, which the dialogs open in. */
	root(): HTMLElement | null;
	slides(): readonly PptxSlide[];
	/** Slide Show > From Beginning. */
	startShow(): void;
	/** Tells which slide of the show is on screen, and when the show is over. */
	live: Pick<LiveDocumentController, 'runningShow'>;
	/** `customization.coach`. */
	options(): CoachHostOptions | undefined;
	locale(): string | undefined;
	translate(key: string): string;
}

export interface CoachController {
	/** Opens the first dialog; nothing listens before the user starts the rehearsal there. */
	start(): void;
	/** The viewer is gone: the microphone is let go and nothing is reported. */
	dispose(): void;
}

export function createCoachController(host: CoachHost): CoachController {
	let current: AbortController | undefined;
	const run = async (root: HTMLElement, own: AbortController): Promise<void> => {
		const { signal } = own;
		const code = await loadForCommand(() => import('../../coach/coach-session'), {
			host: root,
			title: host.translate('pptx.slideShow.rehearseCoach'),
			translate: (key) => host.translate(key),
			signal,
		});
		await code?.rehearseWithCoach(host, root, signal);
	};
	return {
		start() {
			const root = host.root();
			if (current || !root || !host.slides().length || host.options()?.enabled === false) return;
			const own = (current = new AbortController());
			void run(root, own).finally(() => {
				own.abort();
				if (current === own) current = undefined;
			});
		},
		dispose() {
			current?.abort();
			current = undefined;
		},
	};
}
