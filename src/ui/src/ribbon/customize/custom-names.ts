/**
 * What a new tab or group is called, in every language the products have. Apart from the rest of
 * the Customize Ribbon text, because a ribbon draws it before that page is loaded.
 */
import { normalizeLocale } from 'ooxml-core/i18n';
import { isCustomTab } from './layout';

const LOCALES = ['fr', 'de', 'es', 'zh-CN', 'ja', 'ko'] as const;

export type Translations = readonly [string, string, string, string, string, string];

/** The place of `locale` in `Translations`; -1 for English. */
export const localeIndex = (locale: string): number =>
	LOCALES.findIndex((code) => code === normalizeLocale(locale, LOCALES, 'en'));

export const CUSTOM_NAMES = {
	'New Tab': [
		'Nouvel onglet',
		'Neue Registerkarte',
		'Nueva pestaña',
		'新建选项卡',
		'新しいタブ',
		'새 탭',
	],
	'New Group': [
		'Nouveau groupe',
		'Neue Gruppe',
		'Nuevo grupo',
		'新建组',
		'新しいグループ',
		'새 그룹',
	],
} as const satisfies Record<string, Translations>;

/** The label of a tab or group the user made that a layout has no name for. */
export function customName(key: string, locale: string): string {
	const text = isCustomTab(key) ? 'New Tab' : 'New Group';
	return CUSTOM_NAMES[text][localeIndex(locale)] ?? text;
}
