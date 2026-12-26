/** The texts of recording a slide show. `{...}` are filled in. */
export const strings = {
	title: 'Record Slide Show',
	intro:
		'Speak while the slide show runs. What you say on each slide is kept with the slide and plays by itself in the next slide show.',
	replaces:
		'The new recording replaces the narration and the time of every slide you show. Other slides stay as they are.',
	private:
		'The microphone is on only while the slide show runs. The sound is kept in this presentation.',
	shared: 'Everyone in this shared session gets the narration too.',
	start: 'Start recording',
	pause: 'Pause',
	resume: 'Continue',
	stop: 'Stop recording',
	listening: 'Recording',
	paused: 'Paused',
	time: '{slide} on this slide, {total} in all',
	ready: 'The microphone is ready.',
	denied: 'The microphone is blocked. Allow it for this page to record a narration.',
	noMicrophone: 'No microphone was found.',
	unsupported: 'This browser does not let a page use the microphone here.',
	noShow: 'The slide show did not start.',
	captionsOn: 'Live captions are on. They may send your voice to the maker of this browser.',
	lost: 'The microphone is gone. What you recorded so far is kept.',
	quiet: 'No sound has been heard yet. Check the microphone.',
	result: 'Recorded narration',
	keepQuestion:
		'Keep it for these slides? Closing this window keeps it too, and you can undo it in one step.',
	preparing: 'Preparing the sound: {done} of {count}',
	slide: 'Slide {number}: {time}',
	nothing: 'Nothing was recorded.',
	silent: 'No sound was heard on this slide.',
	noSound: 'The sound could not be saved. Only the time is kept.',
	noSoundKept: 'The sound could not be saved. The slide keeps the narration it had.',
	partial: 'The sound ends before the slide does.',
	tooLarge:
		'The sound is too large for this shared session. It stays in your copy, but the others do not get it.',
	gone: 'This slide is no longer in the presentation.',
	readOnly:
		'This presentation cannot be changed right now. Try again when it can, or discard the recording.',
	keep: 'Keep',
	discard: 'Discard',
	close: 'Close',
	narration: 'Narration',
};

export type NarrationStrings = Record<keyof typeof strings, string>;
