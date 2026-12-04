import { SUPPORTED_OFFICE_LOCALES } from 'ooxml-core/i18n';
import { en, type LocaleStrings } from './locales/en';

export type { LocaleStrings, LocalizationKey } from './locales/en';

type TranslatedLocale = 'fr' | 'de' | 'es' | 'zh-CN';
type Dictionary = Partial<LocaleStrings>;

/**
 * Every display locale's strings, keyed by its canonical code. `en` defines the key set and is
 * always here; another language's table stays empty (English shows) until `loadEditorStrings`
 * has loaded its dictionary, so a page in English never downloads the translations. The tables are
 * the objects later lazy parts (Draw, Insert parts) add their strings to.
 */
export const strings: { readonly en: LocaleStrings } & Readonly<
	Record<TranslatedLocale, Dictionary>
> = { en, fr: {}, de: {}, es: {}, 'zh-CN': {} };

/** Canonical codes of the supported display locales, in menu order. */
export const EDITOR_LOCALES = SUPPORTED_OFFICE_LOCALES;

const loaders: Readonly<Record<TranslatedLocale, () => Promise<Dictionary>>> = {
	fr: () => import('./locales/fr').then(({ fr }) => fr),
	de: () => import('./locales/de').then(({ de }) => de),
	es: () => import('./locales/es').then(({ es }) => es),
	'zh-CN': () => import('./locales/zh-CN').then(({ zhCN }) => zhCN),
};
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
	const request = loaders[code]()
		.then((dictionary) => {
			const table = strings[code];
			Object.assign(table, dictionary, { ...table });
			loaded.add(code);
		})
		.finally(() => pending.delete(code));
	pending.set(code, request);
	return request;
}
