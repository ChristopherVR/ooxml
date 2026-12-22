// The Teams translation layer: one dictionary per locale (`locales/<locale>/*.ts`, English is the
// contract), the shared `ooxml-core/i18n` translator for lookup and `{placeholder}` filling, and
// `Intl` for plurals, dates and times. A missing key falls back to English, then to the key.
import {
	createTranslator,
	normalizeLocale,
	SUPPORTED_OFFICE_LOCALES,
	type MessageDictionary,
	type MessageParams,
	type OfficeLocale,
} from 'ooxml-core/i18n';
import { en } from './locales/en';

export type TeamsLocale = OfficeLocale;
export const TEAMS_LOCALES = SUPPORTED_OFFICE_LOCALES;

/** Every key of the English dictionary, the contract of all locales. */
export type TeamsKey = keyof typeof en;
/** A plural message is stored as `<name>.one` and `<name>.other`; this is the shared `<name>`. */
export type TeamsPluralKey = TeamsKey extends infer K
	? K extends `${infer Name}.other`
		? Name
		: never
	: never;

export type TeamsTranslate = (key: TeamsKey, params?: MessageParams) => string;
export type TeamsPlural = (key: TeamsPluralKey, count: number, params?: MessageParams) => string;

export interface TeamsI18n {
	/** The resolved display locale (`en` when none was asked for). */
	readonly locale: TeamsLocale;
	/**
	 * The locale `Intl` formats dates and numbers in. Undefined while no locale was asked for, so
	 * a host that never sets one keeps the browser's own date and time conventions.
	 */
	readonly intl: string | undefined;
	readonly t: TeamsTranslate;
	/** `tn('chat.replies', 3)` picks `chat.replies.one` or `.other` by the locale's plural rules. */
	readonly tn: TeamsPlural;
}

type TranslatedLocale = Exclude<TeamsLocale, 'en'>;
const loaders: Readonly<Record<TranslatedLocale, () => Promise<MessageDictionary>>> = {
	de: () => import('./locales/de').then((m) => m.de),
	es: () => import('./locales/es').then((m) => m.es),
	fr: () => import('./locales/fr').then((m) => m.fr),
	'zh-CN': () => import('./locales/zh-CN').then((m) => m.zhCN),
	ja: () => import('./locales/ja').then((m) => m.ja),
	ko: () => import('./locales/ko').then((m) => m.ko),
};
const loaded: Partial<Record<TranslatedLocale, MessageDictionary>> = {};
const pending = new Map<TranslatedLocale, Promise<void>>();
/** Translators by the asked tag. */
const cache = new Map<string, TeamsI18n>();

/**
 * Every locale's dictionary. Another language reads as English until `loadTeamsMessages` has
 * loaded it, so an English workspace never downloads the translations.
 */
export const TEAMS_MESSAGES: Readonly<Record<TeamsLocale, MessageDictionary>> = {
	en,
	get de() {
		return loaded.de ?? en;
	},
	get es() {
		return loaded.es ?? en;
	},
	get fr() {
		return loaded.fr ?? en;
	},
	get 'zh-CN'() {
		return loaded['zh-CN'] ?? en;
	},
	get ja() {
		return loaded.ja ?? en;
	},
	get ko() {
		return loaded.ko ?? en;
	},
};

/** Whether a locale's dictionary has loaded (English always has). */
export function hasTeamsMessages(locale: TeamsLocale): boolean {
	return locale === 'en' || loaded[locale] !== undefined;
}

/**
 * Loads one language's dictionary, once; translators made before it arrived are dropped so the
 * next `teamsI18n` call speaks it. A failed load keeps English and is retried on the next call.
 */
export function loadTeamsMessages(locale: TeamsLocale): Promise<void> {
	if (locale === 'en' || loaded[locale]) return Promise.resolve();
	const loading = pending.get(locale);
	if (loading) return loading;
	const request = loaders[locale]()
		.then((dictionary) => {
			loaded[locale] = dictionary;
			for (const [asked, made] of cache) if (made.locale === locale) cache.delete(asked);
		})
		.finally(() => pending.delete(locale));
	pending.set(locale, request);
	return request;
}

/**
 * Starts loading the dictionary of the locale `tag` names when it has not loaded, and calls
 * `loaded` once it has (an element renders again). English and loaded locales do nothing.
 */
export function requestTeamsMessages(tag: string | null | undefined, loaded: () => void): void {
	const locale = normalizeTeamsLocale(tag);
	if (!hasTeamsMessages(locale)) void loadTeamsMessages(locale).then(loaded, () => undefined);
}

/** Maps any BCP 47 tag (`de-AT`, `zh-Hans`, `fr_CA`) to a shipped locale, else English. */
export function normalizeTeamsLocale(input: string | null | undefined): TeamsLocale {
	return normalizeLocale(input, TEAMS_LOCALES, 'en');
}

/** The translator for a locale tag. Cached; an empty tag means English with the browser's dates. */
export function teamsI18n(input?: string | null): TeamsI18n {
	const asked = (input ?? '').trim();
	const hit = cache.get(asked);
	if (hit) return hit;
	const locale = normalizeTeamsLocale(asked);
	const translate = createTranslator(TEAMS_MESSAGES[locale], [TEAMS_MESSAGES.en]);
	const rules = new Intl.PluralRules(locale);
	const made: TeamsI18n = {
		locale,
		intl: asked ? locale : undefined,
		t: translate as TeamsTranslate,
		tn: (key, count, params) =>
			translate(`${key}.${rules.select(count) === 'one' ? 'one' : 'other'}`, {
				count,
				...params,
			}),
	};
	cache.set(asked, made);
	return made;
}
