/**
 * Continues a recalculation that outlasted the edit that started it. The edit session computes for
 * at most `FIRST_SLICE_MS` before the edit returns; what is left runs here in short slices with the
 * page free in between, so typing, scrolling and painting go on. The sheet is repainted as values
 * settle, and `percent` gives the status bar its progress once the calculation has taken long
 * enough to be worth showing.
 */
import type { EditSession } from 'ooxml-core/xlsx';

/** How long an edit may calculate before it returns; nearly every workbook is done by then. */
export const FIRST_SLICE_MS = 100;
/** The longest later slice, so a key press never waits noticeably. */
export const SLICE_MS = 24;
/** The same while nobody sees the page, where timers fire once a second at most. */
export const HIDDEN_SLICE_MS = 500;
/** The page's time between two slices. */
const REST_MS = 4;
/** How long a calculation goes on before the status bar shows it. */
export const SHOW_AFTER_MS = 400;
/** How often the sheet and the progress are painted meanwhile. */
export const REPAINT_MS = 250;

export interface CalcSlicesHost {
	session(): EditSession | undefined;
	/** Paints the values computed so far and the progress. */
	repaint(): void;
	/** Whether the page is in the background. */
	hidden(): boolean;
}

export class CalcSlices {
	private timer: ReturnType<typeof setTimeout> | undefined;
	private since: number | undefined;
	private painted = 0;

	constructor(
		private readonly host: CalcSlicesHost,
		private readonly now: () => number = () => performance.now(),
	) {}

	/** Goes on with the session's paused recalculation, if there is one. */
	schedule(): void {
		if (!this.host.session()?.calculation?.progress()) {
			this.stop();
			return;
		}
		if (this.since === undefined) this.since = this.painted = this.now();
		this.timer ??= setTimeout(() => this.slice(), REST_MS);
	}

	stop(): void {
		clearTimeout(this.timer);
		this.timer = undefined;
		this.since = undefined;
	}

	/** How much is computed, 0 to 99, or undefined while there is nothing to show. */
	get percent(): number | undefined {
		if (this.since === undefined || this.now() - this.since < SHOW_AFTER_MS) return undefined;
		const progress = this.host.session()?.calculation?.progress();
		if (!progress) return undefined;
		return Math.min(99, Math.floor((1 - progress.remaining / progress.total) * 100));
	}

	private slice(): void {
		this.timer = undefined;
		const calculation = this.host.session()?.calculation;
		const end = this.now() + (this.host.hidden() ? HIDDEN_SLICE_MS : SLICE_MS);
		// The end is announced by the session, whose listener stops this.
		if (!calculation || calculation.resume(() => end - this.now())) {
			this.stop();
			return;
		}
		this.schedule();
		if (this.now() - this.painted < REPAINT_MS) return;
		this.painted = this.now();
		this.host.repaint();
	}
}
