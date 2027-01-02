/**
 * The question at the end of a slide show that was drawn on: keep the ink on the slides, or
 * discard it. Every way out of it is decided here, for every binding.
 *
 * Only the Discard button discards. Escape and the dialog's close button answer "keep", because
 * nothing is lost by it: the ink lands on the slides as one edit, which Undo takes back. The user
 * who ends a show with Escape and presses it again is not trapped and loses no drawing. A press
 * outside the dialog answers nothing, since the click that advances a show lands there too.
 *
 * A deck that cannot be edited cannot keep ink, so there the show ends without the question and its
 * ink goes with it, as it does with the option to ask switched off.
 *
 * What desktop PowerPoint does on Escape here has not been measured; this is a choice of ours.
 *
 * A key that was already held when the question appeared does not answer it: `activateModalFocus`
 * ignores a repeated Escape, and the focus starts on the dialog itself (`initialFocus`), where
 * the Space or Enter that advanced the show presses no button.
 *
 * @module render/presentation-ink-question
 */

/** Whether the end of a show asks what to do with its ink. Without the question the ink goes. */
export function asksAboutInk(show: {
	/** Something was drawn. */
	hasInk: boolean;
	/** Options > Advanced > "Prompt to keep ink annotations when exiting". */
	prompt: boolean;
	canEdit: boolean;
}): boolean {
	return show.hasInk && show.prompt && show.canEdit;
}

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
