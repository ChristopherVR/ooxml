/**
 * Record > From Beginning and From Current Slide, shared by all five bindings: records the
 * microphone while the show runs and puts the sound on the slides. The dialogs, their texts and the
 * recorder load when it first starts (`narration/narration-session`).
 *
 * @module render/controller/narration-controller
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { loadForCommand } from '../../on-demand-loader';
import type { CanvasSize } from '../../types';
import type { LiveDocumentController } from './live-document-controller';

export type NarrationStart = 'beginning' | 'current';

export interface NarrationHost {
	/** The viewer's root element, which the dialogs open in. */
	root(): HTMLElement | null;
	slides(): readonly PptxSlide[];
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
	translate(key: string): string;
}

export interface NarrationController {
	/** Opens the first dialog; nothing listens before the user starts the recording there. */
	start(from: NarrationStart): void;
	/** The viewer is gone: the microphone is let go. */
	dispose(): void;
}

export function createNarrationController(host: NarrationHost): NarrationController {
	let current: AbortController | undefined;
	const run = async (from: NarrationStart, root: HTMLElement, own: AbortController) => {
		const { signal } = own;
		const code = await loadForCommand(() => import('../../narration/narration-session'), {
			host: root,
			title: host.translate('pptx.ribbon.tab.record'),
			translate: (key) => host.translate(key),
			signal,
		});
		await code?.recordNarration(host, root, from, signal);
	};
	return {
		start(from) {
			const root = host.root();
			if (current || !root || !host.slides().length || !host.canEdit()) return;
			const own = (current = new AbortController());
			void run(from, root, own).finally(() => {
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
