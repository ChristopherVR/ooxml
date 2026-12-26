import { loadFeatureText, type FeatureText } from '../i18n/feature-text';
import { strings as en, type CoachStrings } from './strings/en';

export type CoachText = FeatureText<keyof CoachStrings>;

export const loadCoachText = (locale: string | undefined): Promise<CoachText> =>
	loadFeatureText(locale, en, {
		de: () => import('./strings/de'),
		es: () => import('./strings/es'),
		fr: () => import('./strings/fr'),
		ja: () => import('./strings/ja'),
		ko: () => import('./strings/ko'),
		'zh-CN': () => import('./strings/zh-CN'),
	});
