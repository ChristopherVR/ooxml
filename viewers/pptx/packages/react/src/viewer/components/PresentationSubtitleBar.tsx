/**
 * PresentationSubtitleBar
 *
 * Shows a live subtitle/caption bar during presentation mode.
 * Uses Web Speech API when available and falls back to a
 * localized "not supported" message otherwise.
 */
import {
	captionBarPlacement,
	captionDisplayText,
	listenForCaptions,
	subtitleRecognitionLanguage,
	subtitleSettingsFromOptions,
} from 'ooxml-ui/pptx';
import type { SpeechSupportState } from 'ooxml-ui/pptx';
import React, { useEffect, useRef, useState } from 'react';

import { useTranslation } from '../i18n/use-translation';
import { useViewerOptionsContext } from './viewer-options-context';

// ---------------------------------------------------------------------------
// Props
// ---------------------------------------------------------------------------

export interface PresentationSubtitleBarProps {
	visible: boolean;
	onCaptionChange?: (caption: string) => void;
	/** Leaves the notes of Presenter View free. */
	isPresenterView?: boolean;
}

// ---------------------------------------------------------------------------
// Component
// ---------------------------------------------------------------------------

export function PresentationSubtitleBar({
	visible,
	onCaptionChange,
	isPresenterView = false,
}: PresentationSubtitleBarProps): React.ReactElement | null {
	const { t } = useTranslation();
	const language = subtitleRecognitionLanguage(
		subtitleSettingsFromOptions(useViewerOptionsContext()),
		typeof navigator === 'undefined' ? 'en-US' : navigator.language,
	);
	const [captionText, setCaptionText] = useState<string>('');
	const [supportState, setSupportState] = useState<SpeechSupportState>('unknown');
	const onCaptionChangeRef = useRef(onCaptionChange);
	onCaptionChangeRef.current = onCaptionChange;

	useEffect(() => {
		setCaptionText('');
		if (!visible) {
			return;
		}
		setSupportState('supported');
		return listenForCaptions({
			language,
			onCaption: (caption) => {
				setCaptionText(caption);
				onCaptionChangeRef.current?.(caption);
			},
			onFailure: setSupportState,
		});
	}, [visible, language]);

	if (!visible) {
		return null;
	}

	const renderedText = captionDisplayText(
		supportState,
		captionText,
		t('pptx.subtitles.notSupported'),
		t('pptx.subtitles.listening'),
		t('pptx.record.microphoneFailed'),
	);

	return (
		<div
			className='absolute -translate-x-1/2 z-[70] min-w-[300px]'
			style={captionBarPlacement(isPresenterView)}
		>
			<div className='px-6 py-3 rounded-lg bg-black/75 backdrop-blur-sm border border-white/10'>
				<p className='text-center text-[15px] text-white/70 italic'>{renderedText}</p>
			</div>
		</div>
	);
}
