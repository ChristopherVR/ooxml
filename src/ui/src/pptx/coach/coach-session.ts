/**
 * Slide Show > Rehearse with Coach from the first dialog to the report. Loaded when the command
 * first runs (`render/controller/coach-controller`).
 *
 * Nothing goes into the presentation or its undo steps: no timings, no recording, no report.
 *
 * @module coach/coach-session
 */
import type { CoachReport } from 'ooxml-core/speech';

import { hasOpenDialog } from '../live/editor-busy';
import type { CoachHost } from '../render/controller/coach-controller';
import { focusSlidePane } from '../render/slide-keyboard-focus';
import { defineCoachReport, type PptxUiCoachReport } from './coach-report';
import { setUpRehearsal } from './coach-setup';
import { loadCoachText, type CoachText } from './coach-text';
import { runRehearsal } from './rehearsal';
import { reportSections } from './report-sections';

/** How long a question after the show may take to come up, ms. */
const ASK_MS = 200;

/** The show may have asked what to do with its ink: the report comes after the answer. */
async function questionsAnswered(page: Document, signal: AbortSignal): Promise<void> {
	do {
		await new Promise((resolve) => setTimeout(resolve, ASK_MS));
	} while (!signal.aborted && hasOpenDialog(page));
}

/** Resolves with whether the speaker wants to rehearse again. */
function showReport(
	root: HTMLElement,
	text: CoachText,
	report: CoachReport,
	signal: AbortSignal,
): Promise<boolean> {
	const page = root.ownerDocument;
	defineCoachReport(page.defaultView?.customElements);
	const dialog = page.createElement('pptx-ui-coach-report') as PptxUiCoachReport;
	dialog.view = { text, sections: reportSections(report, text) };
	return new Promise((resolve) => {
		const end = (isAgain: boolean): void => {
			signal.removeEventListener('abort', abort);
			dialog.remove();
			resolve(isAgain);
		};
		const abort = (): void => end(false);
		dialog.addEventListener('coach-again', () => end(true));
		dialog.addEventListener('coach-close', () => end(false));
		signal.addEventListener('abort', abort);
		root.append(dialog);
	});
}

export async function rehearseWithCoach(
	host: CoachHost,
	root: HTMLElement,
	signal: AbortSignal,
): Promise<void> {
	const text = await loadCoachText(host.locale());
	let failure: 'noShow' | undefined;
	while (!signal.aborted) {
		const rehearsal = await setUpRehearsal(root, text, host.options() ?? {}, {
			signal,
			...(failure && { failure }),
		});
		if (!rehearsal) break;
		let report: CoachReport | undefined;
		try {
			report = await runRehearsal(host, root, text, rehearsal, signal);
		} finally {
			// Whatever went wrong, nobody goes on listening.
			rehearsal.microphone.stop();
		}
		await questionsAnswered(root.ownerDocument, signal);
		if (signal.aborted) return;
		failure = report ? undefined : 'noShow';
		if (report && !(await showReport(root, text, report, signal))) break;
	}
	if (signal.aborted) return;
	// A slide show may have built the ribbon anew, so the focus goes back to the command by its name,
	// or to the slide where another tab is open now.
	const command = root
		.querySelector(`[data-ribbon-control="slideShow.setUp.rehearseWithCoach"]`)
		?.shadowRoot?.querySelector('button');
	command?.focus();
	if (!command?.matches(':focus')) focusSlidePane(root);
}
