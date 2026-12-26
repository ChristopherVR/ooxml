/**
 * Record > Clear Recording: PowerPoint's four commands, for the timing or the narration of the
 * current slide or of all slides.
 *
 * @module web-components/clear-recording
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import { clearNarrations } from 'ooxml-core/pptx/editor/render/narration';
import {
	clearSlideTimings,
	containsNarration,
} from 'ooxml-core/pptx/editor/render/slide-operations';

import { showOfficeServiceDialog } from '../../dialog/office-service-dialog';
import { focusRibbonCommand } from '../coach/after-show';
import type { Translator } from '../i18n/translator';
import type { RecordTarget } from '../render/ribbon-record-commands';
import css from './clear-recording.css?raw';

interface Command {
	readonly label: string;
	readonly isAll?: true;
	has(slide: PptxSlide): boolean;
	clear(slides: readonly PptxSlide[], slideIndex?: number): PptxSlide[];
}

const timing = {
	has: ({ transition }: PptxSlide) => transition?.advanceAfterMs !== undefined,
	clear: clearSlideTimings,
};
const narration = {
	has: ({ elements }: PptxSlide) => containsNarration(elements),
	clear: clearNarrations,
};
const COMMANDS: readonly Command[] = [
	{ label: 'pptx.record.clearTiming', ...timing },
	{ label: 'pptx.record.clearAllTimings', isAll: true, ...timing },
	{ label: 'pptx.record.clearNarration', ...narration },
	{ label: 'pptx.record.clearAllNarrations', isAll: true, ...narration },
];

export function clearRecording(
	host: HTMLElement,
	target: () => RecordTarget | undefined,
	t: Translator,
): void {
	if (!target()?.commitSlides || host.querySelector('office-ui-dialog[open]')) return;
	const doc = host.ownerDocument;
	const dialog = showOfficeServiceDialog(
		host,
		t('pptx.record.clearTimings'),
		t('pptx.common.close'),
	);
	const style = doc.createElement('style');
	style.textContent = css;
	const list = doc.createElement('div');
	list.className = 'pptx-clear-recording';
	for (const { label, isAll, has, clear } of COMMANDS) {
		/** Read anew for the click: others may have changed the slides since. */
		const live = (): RecordTarget | undefined => {
			const now = target();
			const slides = isAll ? now?.slides : now?.slides.slice(now.slideIndex, now.slideIndex + 1);
			return slides?.some(has) ? now : undefined;
		};
		const button = doc.createElement('button');
		button.type = 'button';
		button.textContent = t(label);
		button.disabled = !live();
		button.addEventListener('click', () => {
			const now = live();
			now?.commitSlides?.(clear(now.slides, isAll ? undefined : now.slideIndex));
			dialog.close();
			// With nothing left to clear the command is disabled, and takes the focus with it.
			doc.defaultView?.setTimeout(() => {
				if (doc.activeElement === doc.body) focusRibbonCommand(host, 'record.record.fromBeginning');
			}, 50);
		});
		list.append(button);
	}
	dialog.append(style, list);
	dialog.show();
}
