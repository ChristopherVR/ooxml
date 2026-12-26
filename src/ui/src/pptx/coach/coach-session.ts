/**
 * Slide Show > Rehearse with Coach from the first dialog to the report. Loaded when the command
 * first runs (`render/controller/coach-controller`).
 *
 * Nothing goes into the presentation or its undo steps: no timings, no recording, no report.
 *
 * @module coach/coach-session
 */
import type { CoachReport } from 'ooxml-core/speech';

import type { CoachHost } from '../render/controller/coach-controller';
import { focusRibbonCommand, questionsAnswered } from './after-show';
import { defineCoachReport, type PptxUiCoachReport } from './coach-report';
import { setUpRehearsal } from './coach-setup';
import { loadCoachText, type CoachText } from './coach-text';
import { runRehearsal } from './rehearsal';
import { reportSections } from './report-sections';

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
	focusRibbonCommand(root, 'slideShow.setUp.rehearseWithCoach');
}
