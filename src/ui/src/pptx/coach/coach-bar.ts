import { html, nothing } from 'lit';

import { controlStyles, OfficeElement } from '../../base';
import { definer } from '../../registry';
import css from './coach-bar.css?raw';

/** The texts of the bar; a narration brings its own. */
type BarText = 'title' | 'listening' | 'paused' | 'pause' | 'resume' | 'stop';

export interface CoachBarView {
	text: { readonly lang: string; t(key: BarText): string };
	/** The sound is recorded, and the bar has the red sign for it. */
	isRecording?: boolean | undefined;
	/** The time of a recording. */
	time?: string | undefined;
	isPaused: boolean;
	/** False once the microphone is gone: then there is nothing to pause or to go on with. */
	canPause: boolean;
	/** What went wrong, or who else hears the voice. */
	notice: string | undefined;
	tip: string | undefined;
}

/** A press on the bar must not turn the page of the show under it. */
const POINTER_EVENTS = [
	...['pointerdown', 'pointerup', 'mousedown', 'mouseup', 'click', 'dblclick', 'contextmenu'],
	...['touchstart', 'touchend', 'wheel'],
];

/**
 * What the speaker sees during a rehearsal or a recording: `coach-pause` and `coach-stop`. A screen reader hears
 * the state and what went wrong, but no tip: it would talk over the speaker.
 */
export class PptxUiCoachBar extends OfficeElement {
	static override styles = controlStyles(css);
	static override properties = { view: { attribute: false } };
	declare view: CoachBarView | undefined;

	constructor() {
		super();
		this.view = undefined;
		for (const type of POINTER_EVENTS) {
			this.addEventListener(type, (event) => event.stopPropagation());
		}
		// The keys of the show keep working after a press on a button.
		this.addEventListener('mousedown', (event) => event.preventDefault());
		this.addEventListener('keydown', (event) => {
			if (event.key === 'Enter' || event.key === ' ') event.stopPropagation();
		});
	}

	protected override render() {
		const { view } = this;
		if (!view) return nothing;
		const { text, isPaused, canPause, notice, tip, isRecording, time } = view;
		return html`<div
			class=${`card${isPaused ? ' paused' : ''}${isRecording ? ' recording' : ''}`}
			role="group"
			lang=${text.lang}
			aria-label=${text.t('title')}
		>
			<div class="row">
				<p class="status" role="status">${text.t(isPaused ? 'paused' : 'listening')}</p>
				${time ? html`<span class="time">${time}</span>` : nothing}
				${
					canPause
						? html`<button type="button" @click=${() => this.fire('coach-pause', undefined)}
								>${text.t(isPaused ? 'resume' : 'pause')}</button
							>`
						: nothing
				}
				<button type="button" @click=${() => this.fire('coach-stop', undefined)}
					>${text.t('stop')}</button
				>
			</div>
			${tip ? html`<p class="tip">${tip}</p>` : nothing}
			<div role="alert">${notice ? html`<p class="notice">${notice}</p>` : nothing}</div>
		</div>`;
	}
}

export const defineCoachBar = definer('pptx-ui-coach-bar', () => PptxUiCoachBar);
