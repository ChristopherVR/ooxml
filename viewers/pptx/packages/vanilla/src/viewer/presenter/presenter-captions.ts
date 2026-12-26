import { listenForCaptions, subtitleRecognitionLanguage } from 'ooxml-ui/pptx';
import type { SubtitleSettings } from 'ooxml-ui/pptx';

import type { Translator } from '../i18n';

/**
 * Live captions for the presenter console, over the Web Speech API.
 *
 * Lifted out of the old `mountPresenterConsole` so the console itself is pure
 * view: the recogniser outlives individual console mounts (a chrome remount on
 * a locale change must not silence a running caption stream), and its two user
 * messages were the last hard-coded English strings in the presenter path.
 *
 * @module viewer/presenter/presenter-captions
 */

/** A running caption session. */
export interface PresenterCaptions {
	/** Whether captions are currently on. */
	isActive: () => boolean;
	/** Turn captions on or off; returns the new state. */
	toggle: () => boolean;
	/** Stop and release the recogniser. */
	dispose: () => void;
}

export interface PresenterCaptionsOptions {
	settings?: () => SubtitleSettings;
	doc: Document;
	/** Read for each message: the language of the viewer can change. */
	getTranslator: () => Translator;
	/** Publish caption text (or `undefined` to clear) onto the shared snapshot. */
	emit: (patch: { subtitlesVisible: boolean; caption?: string }) => void;
}

export function createPresenterCaptions(options: PresenterCaptionsOptions): PresenterCaptions {
	/** Ends the listening while captions are on. */
	let stopListening: (() => void) | undefined;
	let active = false;

	const stop = (): void => {
		active = false;
		stopListening?.();
		stopListening = undefined;
	};

	const start = (): void => {
		stopListening = listenForCaptions({
			language: subtitleRecognitionLanguage(
				options.settings?.() ?? { spokenLanguage: 'auto' },
				options.doc.defaultView?.navigator.language,
			),
			onCaption: (caption) => options.emit({ subtitlesVisible: true, caption }),
			// Not an error state: the console stays usable, it just says so.
			onFailure: (state) =>
				options.emit({
					subtitlesVisible: true,
					caption: options.getTranslator()(
						state === 'blocked' ? 'pptx.record.microphoneFailed' : 'pptx.subtitles.notSupported',
					),
				}),
		});
	};

	return {
		isActive: () => active,
		toggle: () => {
			if (active) {
				stop();
				options.emit({ subtitlesVisible: false, caption: undefined });
				return false;
			}
			active = true;
			options.emit({ subtitlesVisible: true, caption: '' });
			start();
			return true;
		},
		dispose: stop,
	};
}
