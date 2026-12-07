import type { OfficeOptionCategory, OptionsContext } from '../controls';
import { macroSettingsSection } from '../vba/options';
import type { BackstageOptions } from './backstage-options';

/** The option key of the Trust Center's font download toggle. */
export const FONT_DOWNLOADS_OPTION = 'allowFontDownloads';

/** The toggle's info text (PowerPoint's, naming Word). */
export const FONT_DOWNLOADS_INFO =
	'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Word.';

/**
 * File > Options > Trust Center shows the macro policy and the download setting for missing fonts.
 */
export function trustCategory(
	context: OptionsContext,
	options: BackstageOptions,
	macrosDisabled: boolean,
): OfficeOptionCategory {
	const { t } = context;
	return {
		id: 'trust',
		label: t('Trust Center'),
		description: t('Help keep your documents safe and secure.'),
		sections: [
			...(options.allowFontDownloads === undefined
				? []
				: [
						{
							id: 'trustSettings',
							title: t('Security settings'),
							description: t(
								'These settings help keep the content you open safe. We recommend the defaults.',
							),
							controls: [
								{
									kind: 'toggle' as const,
									key: FONT_DOWNLOADS_OPTION,
									label: t('Download fonts that are not installed or embedded (Google Fonts)'),
									info: t(FONT_DOWNLOADS_INFO),
									...(!options.fontDownloadsLocked
										? {}
										: { disabled: t('This setting is managed by your organization') }),
								},
							],
						},
					]),
			macroSettingsSection(options.locale, macrosDisabled),
		],
	};
}
