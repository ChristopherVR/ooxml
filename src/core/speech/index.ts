/**
 * `ooxml-core/speech`: what a rehearsal coach hears in a voice.
 *
 * DOM-free and format-neutral. The caller owns the microphone and speech recognition and passes in
 * samples and finished phrases; nothing here records, stores or sends either.
 */
export {
	createCoachSession,
	type CoachOptions,
	type CoachSession,
	type SpokenPhrase,
} from './coach';
export type { CoachHostOptions, SpeechProvider, SpeechSound } from './host';
export { coachLanguage, type CoachLanguage, type CoachWording } from './languages';
export type { CoachSlide } from './reading';
export { createSoundAnalyzer, type SoundAnalyzer, type SoundReport } from './sound';
export type { CoachTip, CoachTipKind } from './tips';
export type {
	CoachGap,
	CoachPart,
	CoachReport,
	FillerReport,
	LoudnessReport,
	PaceReport,
	PaceTarget,
	PauseReport,
	PitchReport,
	ReadingReport,
	RepeatReport,
	WordCount,
	WordingReport,
} from './types';
