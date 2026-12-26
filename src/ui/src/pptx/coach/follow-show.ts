/**
 * Starts a slide show and follows it to its end, for what goes on beside it: a rehearsal with the
 * coach, or a narration.
 *
 * @module coach/follow-show
 */
import type { LiveDocumentController } from '../render/controller/live-document-controller';
import type { RunningShow } from '../render/controller/live-show';

/** How long a show may take to come up, ms. */
const START_MS = 10_000;

export type ShowEnd = 'over' | 'notStarted' | 'aborted';

export interface ShowFollower {
	/** The viewer's root element: when it leaves the page, so does the show. */
	readonly root: HTMLElement;
	readonly signal: AbortSignal;
	readonly live: Pick<LiveDocumentController, 'runningShow'>;
	readonly everyMs: number;
	startShow(): void;
	/** The show came up. */
	onStart(): void;
	onLook(show: RunningShow): void;
	onEnd(how: ShowEnd): void;
}

export function followShow(follower: ShowFollower): void {
	const { root, signal, live, everyMs } = follower;
	const startedAt = performance.now();
	let hasStarted = false;
	const end = (how: ShowEnd): void => {
		clearInterval(timer);
		signal.removeEventListener('abort', abort);
		follower.onEnd(how);
	};
	const abort = (): void => end('aborted');
	const timer = setInterval(() => {
		const running = live.runningShow();
		const isRunning = running !== undefined && !running.isOver?.() && root.isConnected;
		if (isRunning && !hasStarted) {
			hasStarted = true;
			follower.onStart();
		}
		if (isRunning) follower.onLook(running);
		else if (hasStarted) end('over');
		else if (performance.now() - startedAt > START_MS) end('notStarted');
	}, everyMs);
	signal.addEventListener('abort', abort);
	try {
		follower.startShow();
	} catch {
		// The dialog comes back and says that the show did not start.
		end('notStarted');
	}
}

/** Puts the bar beside the show where the audience of this page sees it, full screen or not. */
export function placeShowBar(page: Document, bar: HTMLElement): void {
	const place = page.fullscreenElement ?? page.body;
	// A full screen element inside a shadow root shows its own children only.
	const target =
		page.fullscreenElement?.shadowRoot?.fullscreenElement ??
		(place === page.documentElement ? page.body : place);
	if (bar.parentNode !== target) target.append(bar);
	bar.toggleAttribute('data-in-console', !!page.querySelector('[data-pptx-presenter-slide]'));
}
