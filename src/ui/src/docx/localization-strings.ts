import { SUPPORTED_OFFICE_LOCALES } from 'ooxml-core/i18n';
import { loadShareDialogLabels } from '../dialog/share-dialog-locales';
import { en, type LocaleStrings } from './locales/en';
import { enOptions } from './locales/en-options';

export type { LocaleStrings, LocalizationKey } from './locales/en';

type TranslatedLocale = 'fr' | 'de' | 'es' | 'zh-CN' | 'ja' | 'ko';
type Dictionary = Partial<LocaleStrings>;

/**
 * Every display locale's strings, keyed by its canonical code. `en` defines the key set and is
 * always here; another language's table stays empty (English shows) until `loadEditorStrings`
 * has loaded its dictionary, so a page in English never downloads the translations. The tables are
 * the objects later lazy parts (Draw, Insert parts) add their strings to.
 */
export const strings: { readonly en: LocaleStrings } & Readonly<
	Record<TranslatedLocale, Dictionary>
> = { en, fr: {}, de: {}, es: {}, 'zh-CN': {}, ja: {}, ko: {} };

/** Canonical codes of the supported display locales, in menu order. */
export const EDITOR_LOCALES = SUPPORTED_OFFICE_LOCALES;

const loaders: Readonly<Record<TranslatedLocale, () => Promise<Dictionary>>> = {
	fr: () => import('./locales/fr').then(({ fr }) => fr),
	de: () => import('./locales/de').then(({ de }) => de),
	es: () => import('./locales/es').then(({ es }) => es),
	'zh-CN': () => import('./locales/zh-CN').then(({ zhCN }) => zhCN),
	ja: () => import('./locales/ja').then(({ ja }) => ja),
	ko: () => import('./locales/ko').then(({ ko }) => ko),
};
type OptionTexts = Readonly<Record<string, string>>;
const optionTexts: Partial<Record<string, OptionTexts>> = { en: enOptions };
const optionLoaders: Readonly<Record<TranslatedLocale, () => Promise<OptionTexts>>> = {
	fr: () => import('./locales/options').then(({ frOptions }) => frOptions),
	de: () => import('./locales/options').then(({ deOptions }) => deOptions),
	es: () => import('./locales/options').then(({ esOptions }) => esOptions),
	'zh-CN': () => import('./locales/options').then(({ zhOptions }) => zhOptions),
	ja: () => import('./locales/options').then(({ jaOptions }) => jaOptions),
	ko: () => import('./locales/options').then(({ koOptions }) => koOptions),
};

/**
 * `text` in the wording the Office options share (AutoRecover and its dialog), which can differ from
 * the editor's own word for the same English text. English until the locale has loaded.
 */
export const optionText = (locale: string, text: string): string =>
	optionTexts[locale]?.[text] ?? text;

const loaded = new Set<TranslatedLocale>();
const pending = new Map<TranslatedLocale, Promise<void>>();

/** Whether `locale`'s dictionary is in `strings` (English always is). */
export function hasEditorStrings(locale: string): boolean {
	return locale === 'en' || loaded.has(locale as TranslatedLocale);
}

/**
 * Loads one display language's dictionary into `strings`, once. Strings a lazy part added to the
 * table before it arrived are kept. A failed load leaves English and is retried on the next call.
 */
export function loadEditorStrings(locale: string): Promise<void> {
	if (hasEditorStrings(locale) || !(locale in loaders)) return Promise.resolve();
	const code = locale as TranslatedLocale;
	const loading = pending.get(code);
	if (loading) return loading;
	const request = Promise.all([
		loaders[code](),
		optionLoaders[code](),
		// File > Share shows the Share dialog's captions.
		loadShareDialogLabels(),
	])
		.then(([dictionary, options]) => {
			optionTexts[code] = options;
			const table = strings[code];
			Object.assign(table, dictionary, { ...table });
			loaded.add(code);
		})
		.finally(() => pending.delete(code));
	pending.set(code, request);
	return request;
}
