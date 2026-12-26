/**
 * Turns what was recorded on each slide into what the presentation keeps, and says for each what
 * went wrong. One slide that fails does not take the others with it.
 *
 * @module narration/narration-sounds
 */
import type { SlideNarration } from 'ooxml-core/pptx/editor/render/narration';

import { readSoundFileAsDataUrl } from '../render/slide-transition-sound';
import { recordedWav } from '../web-components/recorded-wav';
import { SILENCE } from './narration-show';
import type { RecordedSlide } from './slide-recorder';

/** How much shorter than its slide a sound may be, s. */
const SHORT_BY = 2;

/** Named as the texts that tell of it. */
export type SoundProblem = 'silent' | 'noSound' | 'partial';

export interface NarratedSlide extends SlideNarration {
	readonly id: string;
	readonly problem: SoundProblem | undefined;
}

async function narrate(
	{ id, shownMs, parts }: RecordedSlide,
	view: Window & typeof globalThis,
): Promise<NarratedSlide> {
	try {
		const wav = await recordedWav(parts, view);
		const dataUrl = wav && (await readSoundFileAsDataUrl(wav.file));
		if (dataUrl) {
			const { seconds, peak } = wav;
			return {
				id,
				shownMs,
				sound: { dataUrl, mimeType: 'audio/wav', seconds },
				problem:
					peak <= SILENCE ? 'silent' : seconds + SHORT_BY < shownMs / 1000 ? 'partial' : undefined,
			};
		}
	} catch {
		// Not a sound this browser can read back, or more than fits into its memory.
	}
	return { id, shownMs, problem: 'noSound' };
}

/** One after the other: an hour of sound is large while it is converted. */
export async function narrateSlides(
	recorded: readonly RecordedSlide[],
	view: Window & typeof globalThis,
	signal: AbortSignal,
	onProgress: (done: number) => void,
): Promise<NarratedSlide[]> {
	const slides: NarratedSlide[] = [];
	for (const slide of recorded) {
		if (signal.aborted) break;
		onProgress(slides.length);
		slides.push(await narrate(slide, view));
	}
	return slides;
}
