/**
 * Whether a narration is being recorded over the running slide show. Such a show goes on only when
 * the speaker turns the page, stops at its end, and keeps the earlier narrations silent, whatever
 * the presentation is set to.
 *
 * It is a mark on the page, not a variable: the audience window of Presenter View is a page of its
 * own, and its loudspeakers must not play an old narration into the microphone.
 *
 * @module render/recording-show
 */
const MARK = 'data-pptx-recording-show';

/** Called by the recording itself, before its show starts and after it ended. */
export function markRecordingShow(page: Document, isRecording: boolean): void {
	page.documentElement.toggleAttribute(MARK, isRecording);
}

export function isRecordingShow(): boolean {
	if (typeof document === 'undefined') return false;
	try {
		return [document, window.opener?.document as Document | undefined].some((page) =>
			page?.documentElement.hasAttribute(MARK),
		);
	} catch {
		// Opened by a page from elsewhere.
		return false;
	}
}
