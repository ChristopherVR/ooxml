import { activateModalFocus, answerInkQuestion } from 'ooxml-ui/pptx';
import type { InkQuestionAnswer, InkQuestionExit } from 'ooxml-ui/pptx';

import type { Translator } from '../i18n';
import { appendDialogFooter } from '../ui/dialog-footer';
import { mountPortal } from '../ui/portal';

export type KeepAnnotationsChoice = InkQuestionAnswer;

/**
 * Open the exit prompt used when a slide show contains temporary ink. `answerInkQuestion` decides
 * what Escape means; a press outside the dialog answers nothing.
 */
export function promptKeepAnnotations(
	doc: Document,
	t: Translator,
	annotationCount: number,
	slideCount: number,
): Promise<KeepAnnotationsChoice> {
	return new Promise((resolve) => {
		const backdrop = doc.createElement('div');
		backdrop.className = 'pptxv-parity-backdrop pptxv-keep-annotations';
		const dialog = doc.createElement('section');
		dialog.className = 'pptxv-parity-dialog';
		dialog.setAttribute('role', 'dialog');
		dialog.setAttribute('aria-modal', 'true');
		const title = doc.createElement('h2');
		title.textContent = t('pptx.keepAnnotations.title');
		dialog.setAttribute('aria-label', title.textContent);
		dialog.tabIndex = -1;
		const body = doc.createElement('div');
		body.className = 'pptxv-parity-body';
		body.textContent = t('pptx.keepAnnotations.description', {
			count: annotationCount,
			slides: slideCount,
		});
		const footer = doc.createElement('footer');
		footer.className = 'pptxv-parity-footer';
		let releaseFocus: (() => void) | undefined;
		const leave = (exit: InkQuestionExit): void => {
			const choice = answerInkQuestion(exit);
			if (choice) {
				releaseFocus?.();
				backdrop.remove();
				resolve(choice);
			}
		};
		appendDialogFooter(
			doc,
			footer,
			[
				{ id: 'discard', label: t('pptx.keepAnnotations.discard') },
				{ id: 'keep', label: t('pptx.keepAnnotations.keep'), variant: 'primary' },
			],
			(id) => leave(id === 'keep' ? 'keep' : 'discard'),
		);
		dialog.append(title, body, footer);
		backdrop.append(dialog);
		mountPortal(doc, t, backdrop);
		releaseFocus = activateModalFocus(dialog, {
			initialFocus: dialog,
			onEscape: () => leave('escape'),
		});
	});
}
