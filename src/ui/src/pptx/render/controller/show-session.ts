/**
 * One thing at a time that goes on beside a slide show, from its first dialog to its last: a
 * rehearsal with the coach, or a recording. Its code loads when it first starts.
 *
 * @module render/controller/show-session
 */
import type { PptxSlide } from 'ooxml-core/pptx';

import { loadForCommand } from '../../on-demand-loader';
import type { LiveDocumentController } from './live-document-controller';

export interface ShowSessionHost {
	/** The viewer's root element, which the dialogs open in. */
	root(): HTMLElement | null;
	slides(): readonly PptxSlide[];
	translate(key: string): string;
	/**
	 * Tells which slide of the show is on screen, when the show is over, and when another
	 * presentation is opened.
	 */
	live: Pick<LiveDocumentController, 'runningShow'> &
		Partial<Pick<LiveDocumentController, 'onReplaced'>>;
}

export interface ShowSession<T> {
	/** Opens the first dialog; nothing listens before the user starts there. */
	start(how: T): void;
	/** The viewer is gone: the microphone is let go. */
	dispose(): void;
}

/**
 * What others store waits until this is over: a version that takes the place of the open slides
 * right after the show would take what was just recorded with it.
 */
function holdDeck({ body }: Document): () => void {
	const mark = body.ownerDocument.createElement('span');
	mark.dataset['pptxHeldText'] = '';
	mark.style.position = 'absolute';
	body.append(mark);
	return () => mark.remove();
}

export function createShowSession<T, Code>(
	host: ShowSessionHost,
	/** The key of the command's name. */
	title: string,
	mayStart: () => boolean,
	load: () => Promise<Code>,
	run: (code: Code, root: HTMLElement, signal: AbortSignal, how: T) => Promise<void>,
	/** What it makes goes onto the slides that are open now, so they have to stay until then. */
	isForSlides = false,
): ShowSession<T> {
	let current: AbortController | undefined;
	const follow = async (root: HTMLElement, { signal }: AbortController, how: T): Promise<void> => {
		const code = await loadForCommand(load, {
			host: root,
			title: host.translate(title),
			translate: (key) => host.translate(key),
			signal,
		});
		if (code) await run(code, root, signal, how);
	};
	return {
		start(how) {
			const root = host.root();
			if (current || !root || !host.slides().length || !mayStart()) return;
			const own = (current = new AbortController());
			const release = isForSlides ? holdDeck(root.ownerDocument) : undefined;
			const forget = host.live.onReplaced?.(() => {
				if (isForSlides || host.live.runningShow()) own.abort();
			});
			void follow(root, own, how).finally(() => {
				release?.();
				forget?.();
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
