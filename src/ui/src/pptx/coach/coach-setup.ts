/**
 * The dialog before a rehearsal: asks for the language and who may recognise the words, and for the
 * microphone once the person starts. What sends the voice away is never chosen here by itself, and
 * online recognition is asked for anew every time.
 *
 * @module coach/coach-setup
 */
import type { CoachHostOptions, SpeechProvider } from 'ooxml-core/speech';

import { getSpeechRecognitionCtor } from '../render/presentation-subtitles';
import { SUBTITLE_LANGUAGES } from '../render/subtitle-settings';
import { defineCoachStart, type CoachStartView, type PptxUiCoachStart } from './coach-start';
import type { CoachText } from './coach-text';
import { openMicrophone, type Microphone } from './microphone';
import { deviceSpeech, installDeviceSpeech, knowsLanguage, type WordSource } from './words';

export interface Rehearsal {
	language: string;
	showsTips: boolean;
	source: WordSource;
	provider: SpeechProvider | undefined;
	microphone: Microphone;
}

/** Kept until the page is closed, so a second rehearsal starts as the first one did. */
const last: { language?: string; showsTips: boolean; provider?: string } = { showsTips: true };

function languagesFor(view: Window, lang: string): CoachStartView['languages'] {
	const names = new Intl.DisplayNames([lang], { type: 'language' });
	const own = view.navigator.languages?.filter((tag) => /^[a-z]{2,3}(?:-|$)/iu.test(tag)) ?? [];
	const tags = [...own, ...SUBTITLE_LANGUAGES.filter((tag) => tag !== 'auto')];
	return [...new Set(tags)].map((value) => ({ value, label: names.of(value) ?? value }));
}

export function setUpRehearsal(
	root: HTMLElement,
	text: CoachText,
	options: CoachHostOptions,
	{ signal, failure }: { signal: AbortSignal; failure?: CoachStartView['failure'] },
): Promise<Rehearsal | undefined> {
	const view = root.ownerDocument.defaultView;
	if (!view || signal.aborted) return Promise.resolve(undefined);
	defineCoachStart(view.customElements);
	const speech = typeof options.speech?.listen === 'function' ? options.speech : undefined;
	const languages = languagesFor(view, text.lang);
	const dialog = root.ownerDocument.createElement('pptx-ui-coach-start') as PptxUiCoachStart;
	const show = (change: Partial<CoachStartView>): void => {
		dialog.view = { ...(dialog.view as CoachStartView), ...change };
	};
	let ready: Microphone | undefined;
	let asked = 0;

	/** Looks at what `language` allows. */
	const choose = async (language: string): Promise<void> => {
		const own = ++asked;
		const provider = speech && knowsLanguage(speech, language) ? speech : undefined;
		const offersOnline = options.allowsOnlineSpeech === true && getSpeechRecognitionCtor() !== null;
		show({
			choice: {
				language,
				showsTips: dialog.view?.choice.showsTips ?? last.showsTips,
				...(provider && {
					usesProvider: dialog.view?.choice.usesProvider ?? last.provider === provider.name,
				}),
				...(offersOnline && { usesOnline: false }),
			},
			providerName: provider?.name,
			device: undefined,
		});
		if (options.allowsDeviceSpeech === false) return show({ device: 'unavailable' });
		// The browser may be downloading it already, for another page for one.
		const look = async (): Promise<void> => {
			const device = await deviceSpeech(language);
			if (own !== asked) return;
			show({ device });
			if (device === 'downloading') setTimeout(() => void look(), 2000);
		};
		await look();
	};
	const download = async (): Promise<void> => {
		const own = asked;
		show({ device: 'downloading' });
		const isDone = await installDeviceSpeech(dialog.view?.choice.language ?? '');
		if (own === asked) show({ device: isDone ? 'available' : 'unavailable' });
	};

	return new Promise((resolve) => {
		const end = (rehearsal?: Rehearsal): void => {
			asked++;
			signal.removeEventListener('abort', abort);
			if (!rehearsal) ready?.stop();
			dialog.remove();
			resolve(rehearsal);
		};
		const abort = (): void => end();
		const start = async (): Promise<void> => {
			if (dialog.view?.isBusy) return;
			show({ failure: undefined, isBusy: true });
			const microphone = ready ?? (await openMicrophone(view));
			if (!dialog.isConnected) {
				if (typeof microphone !== 'string') microphone.stop();
				return;
			}
			if (typeof microphone === 'string') return show({ failure: microphone, isBusy: false });
			ready = microphone;
			microphone.onLost = () => {
				microphone.stop();
				ready = undefined;
				show({ failure: 'noMicrophone', isReady: false });
			};
			// The question about the microphone may have taken longer than a click lets a page go to
			// full screen: then a second one does.
			if (view.navigator.userActivation?.isActive === false) {
				return show({ isReady: true, isBusy: false });
			}
			const { choice, device } = dialog.view as CoachStartView;
			const { language, showsTips, usesProvider, usesOnline } = choice;
			last.language = language;
			last.showsTips = showsTips;
			if (usesProvider !== undefined) last.provider = usesProvider ? (speech?.name ?? '') : '';
			end({
				language,
				showsTips,
				source: usesProvider
					? 'provider'
					: usesOnline
						? 'online'
						: device === 'available'
							? 'device'
							: 'none',
				provider: speech,
				microphone,
			});
		};
		dialog.addEventListener('coach-choice', ((event: CustomEvent<object>) => {
			const choice = { ...(dialog.view as CoachStartView).choice, ...event.detail };
			if ('language' in event.detail) return void choose(choice.language);
			// One listener at a time.
			if ('usesProvider' in event.detail && choice.usesOnline) choice.usesOnline = false;
			if ('usesOnline' in event.detail && choice.usesProvider) choice.usesProvider = false;
			show({ choice });
		}) as EventListener);
		dialog.addEventListener('coach-download', () => void download());
		dialog.addEventListener('coach-start', () => void start());
		dialog.addEventListener('coach-close', () => end());
		signal.addEventListener('abort', abort);
		dialog.view = {
			text,
			languages,
			choice: { language: '', showsTips: last.showsTips },
			device: undefined,
			providerName: undefined,
			failure,
			isBusy: false,
			isReady: false,
		};
		void choose(last.language ?? languages[0]?.value ?? 'en-US');
		root.append(dialog);
	});
}
