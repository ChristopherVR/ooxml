import { loadFeatureText, type FeatureText } from '../i18n/feature-text';
import { strings as en, type NarrationStrings } from './strings/en';

export type NarrationText = FeatureText<keyof NarrationStrings>;

export const loadNarrationText = (locale: string | undefined): Promise<NarrationText> =>
	loadFeatureText(locale, en, {
		de: () => import('./strings/de'),
		es: () => import('./strings/es'),
		fr: () => import('./strings/fr'),
		ja: () => import('./strings/ja'),
		ko: () => import('./strings/ko'),
		'zh-CN': () => import('./strings/zh-CN'),
	});
