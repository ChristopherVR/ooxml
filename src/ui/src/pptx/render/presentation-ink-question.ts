/**
 * The question at the end of a slide show that was drawn on: keep the ink on the slides, or
 * discard it. Every way out of it is decided here, for every binding.
 *
 * Only the Discard button discards. Escape and the dialog's close button answer "keep", because
 * nothing is lost by it: the ink lands on the slides as one edit, which Undo takes back. The user
 * who ends a show with Escape and presses it again is not trapped and loses no drawing. A press
 * outside the dialog answers nothing, since the click that advances a show lands there too.
 *
 * What desktop PowerPoint does on Escape here has not been measured; this is a choice of ours.
 *
 * A key that was already held when the question appeared does not answer it: `activateModalFocus`
 * ignores a repeated Escape, and the focus starts on the dialog itself (`initialFocus`), where
 * the Space or Enter that advanced the show presses no button.
 *
 * @module render/presentation-ink-question
 */

/** How a modal dialog was left without one of its own buttons. */
export type ModalCloseReason = 'escape' | 'close' | 'outside';

/** How the question about ink was left. */
export type InkQuestionExit = 'keep' | 'discard' | ModalCloseReason;

export type InkQuestionAnswer = 'keep' | 'discard';

/** The answer an exit stands for, or null when the question stays open. */
export function answerInkQuestion(exit: InkQuestionExit): InkQuestionAnswer | null {
	switch (exit) {
		case 'discard':
			return 'discard';
		case 'outside':
			return null;
		default:
			return 'keep';
	}
}
