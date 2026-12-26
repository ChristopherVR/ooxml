import { loadFeatureText, type FeatureText } from '../i18n/feature-text';
import { strings as en, type DesignerStrings } from './strings/en';

export type DesignerText = FeatureText<keyof DesignerStrings>;

export const loadDesignerText = (locale: string | undefined): Promise<DesignerText> =>
	loadFeatureText(locale, en, {
		de: () => import('./strings/de'),
		es: () => import('./strings/es'),
		fr: () => import('./strings/fr'),
		ja: () => import('./strings/ja'),
		ko: () => import('./strings/ko'),
		'zh-CN': () => import('./strings/zh-CN'),
	});
