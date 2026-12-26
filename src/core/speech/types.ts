/**
 * What a rehearsal is measured by, and the report it ends with. The report holds numbers and single
 * words, never a recording or a transcript.
 *
 * @module speech/types
 */

/** Why a part of the report has nothing to say. */
export type CoachGap =
	/** Needs speech recognition, which was off or gave hardly any words of what was said. */
	| 'noRecognition'
	/** Needs the microphone's sound, which was not analysed or had no speech in it. */
	| 'noSound'
	/** There is no word list or target for the language spoken. */
	| 'language'
	/** Too little speech to judge. */
	| 'tooShort'
	/** The slides shown have no text long enough to read aloud. */
	| 'noSlideText';

export type CoachPart<T> = ({ isAvailable: true } & T) | { isAvailable: false; reason: CoachGap };

export interface WordCount {
	word: string;
	count: number;
}

export interface PaceTarget {
	/** Words per minute. */
	min: number;
	max: number;
}

export interface PaceReport {
	wordsPerMinute: number;
	target: PaceTarget;
	verdict: 'slow' | 'good' | 'fast';
	/** The pace through the rehearsal, one value for each stretch with speech. */
	timeline: Array<{ startMs: number; wordsPerMinute: number }>;
	/** Counted from the sound's syllables instead of recognised words: only a rough figure. */
	isEstimated: boolean;
}

export interface FillerReport {
	total: number;
	perMinute: number;
	words: WordCount[];
}

export interface RepeatReport {
	/** Words said twice in a row ("the the"). */
	stumbles: WordCount[];
	/** Words that come back often and are not on the slides. */
	overused: WordCount[];
}

export interface WordingReport {
	phrases: Array<WordCount & { suggestion?: string | undefined }>;
}

export interface ReadingReport {
	slides: Array<{
		slideIndex: number;
		/** Share of the slide's sentences that were read out word for word, 0 to 1. */
		share: number;
		isRead: boolean;
	}>;
}

export interface PauseReport {
	count: number;
	averageMs: number;
	longestMs: number;
	/** Pauses of three seconds or more. */
	longCount: number;
	/** Speaking time as a share of the whole, 0 to 1. */
	speakingShare: number;
}

export interface PitchReport {
	/** How far the voice moves around its middle, in semitones (standard deviation). */
	semitones: number;
	/** Share of the measured stretches in which it hardly moved, 0 to 1. */
	flatShare: number;
	isFlat: boolean;
}

export interface LoudnessReport {
	/** Middle level while speaking, dB below full scale. */
	level: number;
	/** How far speech stands out from the room, dB. */
	overNoise: number;
	isQuiet: boolean;
}

export interface CoachReport {
	durationMs: number;
	slideCount: number;
	/** Words were recognised for only part of what was said, so their counts are too low. */
	isPartlyRecognized: boolean;
	pace: CoachPart<PaceReport>;
	fillers: CoachPart<FillerReport>;
	repeats: CoachPart<RepeatReport>;
	wording: CoachPart<WordingReport>;
	reading: CoachPart<ReadingReport>;
	pauses: CoachPart<PauseReport>;
	pitch: CoachPart<PitchReport>;
	loudness: CoachPart<LoudnessReport>;
}
