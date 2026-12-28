<script lang="ts">
	import {
		captionBarPlacement,
		captionDisplayText,
		listenForCaptions,
		subtitleRecognitionLanguage,
		subtitleSettingsFromOptions,
	} from 'ooxml-ui/pptx';
	import type { SpeechSupportState } from 'ooxml-ui/pptx';

	import { useTranslator } from '../../i18n/context';
	import { useViewerOptions } from '../state/viewer-options-context';

	const {
		enabled,
		isPresenterView = false,
		oncaption,
	}: {
		enabled: boolean;
		/** Leaves the notes of Presenter View free. */
		isPresenterView?: boolean;
		/** What was recognized, whenever it changes. */
		oncaption?: (text: string) => void;
	} = $props();
	const t = useTranslator();
	const options = useViewerOptions();
	let support = $state<SpeechSupportState>('unknown');
	let caption = $state('');
	$effect(() => {
		const language = subtitleRecognitionLanguage(
			subtitleSettingsFromOptions(options.options),
			navigator.language,
		);
		caption = '';
		if (!enabled) {
			return;
		}
		support = 'supported';
		return listenForCaptions({
			language,
			onCaption: (text) => {
				caption = text;
				oncaption?.(text);
			},
			onFailure: (state) => {
				support = state;
			},
		});
	});
	const placement = $derived(captionBarPlacement(isPresenterView));
	const text = $derived(
		captionDisplayText(
			support,
			caption,
			t('pptx.subtitles.notSupported'),
			t('pptx.subtitles.listening'),
			t('pptx.record.microphoneFailed'),
		),
	);
</script>

{#if enabled}
	<div
		class="bar"
		style:bottom={placement.bottom}
		style:left={placement.left}
		style:max-width={placement.maxWidth}
		role="status"
		aria-live="polite"
	>
		{text}
	</div>
{/if}

<style>
	.bar {
		position: absolute;
		z-index: 72;
		min-width: 300px;
		transform: translateX(-50%);
		box-sizing: border-box;
		padding: 10px 18px;
		border-radius: 8px;
		background: #000c;
		color: #fff;
		text-align: center;
		font-size: 18px;
		line-height: 1.4;
		pointer-events: none;
	}
</style>
