/**
 * The Visio ribbon's translator. The ribbon is built from English text (`ribbon-*.ts`), and its
 * dictionaries (`locales/`) are keyed by that English text, so a locale change translates the
 * built elements in place and a missing entry keeps the English wording. Dynamic wording is
 * handled by `{placeholder}` templates, the "label (shortcut)" and "label: reason" tooltip forms
 * and sentence-by-sentence lookup.
 */
import { interpolate, normalizeLocale, optionStrings } from 'ooxml-core/i18n';
import { enCommands } from './locales/en-commands';
import { enText } from './locales/en-text';
import { enBackstage } from './locales/en-backstage';
import { VISIO_TRUST_STRINGS } from './locales/trust-center';

export const VISIO_LOCALES = ['en', 'de', 'es', 'fr', 'zh-CN', 'ja', 'ko'] as const;
export type VisioLocale = (typeof VISIO_LOCALES)[number];
type Dictionary = Readonly<Record<string, string>>;
type TranslatedLocale = Exclude<VisioLocale, 'en'>;

const english: Dictionary = {
	...enCommands,
	...enText,
	...enBackstage,
	...VISIO_TRUST_STRINGS.en,
};

/** The options strings every product shares; Japanese and Korean arrive with their dictionaries. */
const sharedOptions: Partial<Record<VisioLocale, Dictionary>> = { ...optionStrings };

/** `text` in the wording the Office options share, English until the locale has loaded. */
export const sharedOptionText = (locale: VisioLocale, text: string): string =>
	sharedOptions[locale]?.[text] ?? text;

/** Each translation's command, text and backstage tables, loaded with `loadVisioRibbonStrings`. */
const loaders: Readonly<Record<TranslatedLocale, () => Promise<Dictionary[]>>> = {
	de: () =>
		Promise.all([
			import('./locales/de-commands').then((m) => m.deCommands),
			import('./locales/de-text').then((m) => m.deText),
			import('./locales/de-backstage').then((m) => m.deBackstage),
		]),
	es: () =>
		Promise.all([
			import('./locales/es-commands').then((m) => m.esCommands),
			import('./locales/es-text').then((m) => m.esText),
			import('./locales/es-backstage').then((m) => m.esBackstage),
		]),
	fr: () =>
		Promise.all([
			import('./locales/fr-commands').then((m) => m.frCommands),
			import('./locales/fr-text').then((m) => m.frText),
			import('./locales/fr-backstage').then((m) => m.frBackstage),
		]),
	'zh-CN': () =>
		Promise.all([
			import('./locales/zh-CN-commands').then((m) => m.zhCNCommands),
			import('./locales/zh-CN-text').then((m) => m.zhCNText),
			import('./locales/zh-CN-backstage').then((m) => m.zhCNBackstage),
		]),
	ja: () =>
		Promise.all([
			import('./locales/ja-commands').then((m) => m.jaCommands),
			import('./locales/ja-text').then((m) => m.jaText),
			import('./locales/ja-backstage').then((m) => m.jaBackstage),
			import('ooxml-core/i18n/japanese-korean').then((m) => {
				sharedOptions.ja = m.jaOptionStrings;
				return {};
			}),
		]),
	ko: () =>
		Promise.all([
			import('./locales/ko-commands').then((m) => m.koCommands),
			import('./locales/ko-text').then((m) => m.koText),
			import('./locales/ko-backstage').then((m) => m.koBackstage),
			import('ooxml-core/i18n/japanese-korean').then((m) => {
				sharedOptions.ko = m.koOptionStrings;
				return {};
			}),
		]),
};
const loaded: Partial<Record<TranslatedLocale, Dictionary>> = {};
/** Each locale's `{name}` templates, built on first use (see `templatesOf`). */
const templateCache = new Map<VisioLocale, [RegExp, string, string[]][]>();
const pending = new Map<TranslatedLocale, Promise<void>>();

/**
 * Every dictionary, English first: its keys are the contract the other locales must meet. Another
 * language reads as English until `loadVisioRibbonStrings` has loaded it, so an English page never
 * downloads the translations.
 */
export const VISIO_RIBBON_STRINGS: Readonly<Record<VisioLocale, Dictionary>> = {
	en: english,
	get de() {
		return loaded.de ?? english;
	},
	get es() {
		return loaded.es ?? english;
	},
	get fr() {
		return loaded.fr ?? english;
	},
	get 'zh-CN'() {
		return loaded['zh-CN'] ?? english;
	},
	get ja() {
		return loaded.ja ?? english;
	},
	get ko() {
		return loaded.ko ?? english;
	},
};

/** Whether `locale`'s dictionary has loaded (English always has). */
export function hasVisioRibbonStrings(locale: VisioLocale): boolean {
	return locale === 'en' || loaded[locale] !== undefined;
}

/** Loads one language's ribbon dictionary, once; a failed load keeps English and is retried. */
export function loadVisioRibbonStrings(locale: VisioLocale): Promise<void> {
	if (locale === 'en' || loaded[locale]) return Promise.resolve();
	const loading = pending.get(locale);
	if (loading) return loading;
	const request = loaders[locale]()
		.then((tables) => {
			loaded[locale] = Object.assign({}, ...tables, VISIO_TRUST_STRINGS[locale]) as Dictionary;
			templateCache.delete(locale);
		})
		.finally(() => pending.delete(locale));
	pending.set(locale, request);
	return request;
}

/** Maps any BCP 47 tag to a supported locale (`de-AT` is German, `zh-Hans` Chinese), else English. */
export function normalizeVisioLocale(value: string | null | undefined): VisioLocale {
	return normalizeLocale(value, VISIO_LOCALES, 'en');
}

/** The `{name}` templates of a locale as [matcher, translation, placeholder names]. */
function templatesOf(locale: VisioLocale): [RegExp, string, string[]][] {
	let found = templateCache.get(locale);
	if (found) return found;
	found = [];
	for (const key of Object.keys(VISIO_RIBBON_STRINGS.en)) {
		if (!key.includes('{')) continue;
		const names: string[] = [];
		const source = key
			.split(/\{(\w+)\}/)
			.map((part, i) => {
				if (i % 2 === 0) return part.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
				names.push(part);
				return '(.+?)';
			})
			.join('');
		found.push([new RegExp(`^${source}$`), VISIO_RIBBON_STRINGS[locale][key] ?? key, names]);
	}
	templateCache.set(locale, found);
	return found;
}

/** Translates `text` exactly as written, or returns undefined. */
function exact(locale: VisioLocale, text: string): string | undefined {
	const dictionary = VISIO_RIBBON_STRINGS[locale];
	if (Object.hasOwn(dictionary, text)) return dictionary[text];
	for (const [pattern, translation, names] of templatesOf(locale)) {
		const match = pattern.exec(text);
		if (!match) continue;
		const values: Record<string, string> = {};
		names.forEach((name, i) => {
			const value = match[i + 1] ?? '';
			values[name] = translateRibbonText(locale, value);
		});
		return interpolate(translation, values);
	}
	return undefined;
}

const isSpace = (char: string): boolean => /\s/.test(char);

/**
 * `text` cut into sentences, each starting with a non-space, ending at a full stop and keeping the
 * spaces after it; `undefined` unless the sentences cover all of `text`. A single forward scan:
 * the equivalent pattern backtracks quadratically on long text without a full stop.
 */
function splitSentences(text: string): string[] | undefined {
	const sentences: string[] = [];
	let start = 0;
	while (start < text.length) {
		const first = text.charAt(start);
		if (first === '.' || isSpace(first)) return undefined;
		const stop = text.indexOf('.', start);
		if (stop < 0) return undefined;
		let end = stop + 1;
		while (end < text.length && isSpace(text.charAt(end))) end++;
		if (end === stop + 1 && end < text.length) return undefined;
		sentences.push(text.slice(start, end));
		start = end;
	}
	return sentences;
}

/**
 * The English ribbon wording `text` in `locale`. Tooltips are `label (shortcut)`, `label: reason`
 * and `label: not available yet. reason`; anything unknown stays English.
 */
export function translateRibbonText(locale: VisioLocale, text: string): string {
	if (locale === 'en') return text;
	const direct = exact(locale, text);
	if (direct !== undefined) return direct;
	const unavailable = /^(.+?): not available yet\. (.*)$/s.exec(text);
	if (unavailable) {
		const template = VISIO_RIBBON_STRINGS[locale]['{label}: not available yet. {reason}'];
		return interpolate(template ?? text, {
			label: translateRibbonText(locale, unavailable[1] ?? ''),
			reason: translateRibbonText(locale, unavailable[2] ?? ''),
		});
	}
	const shortcut = /^(.+?) (\([^()]*\))$/.exec(text);
	if (shortcut) {
		const label = exact(locale, shortcut[1] ?? '');
		if (label !== undefined) return `${label} ${shortcut[2]}`;
	}
	// "Label: reason" split at the first ": " (a string search: no backtracking on crafted text).
	const colon = text.indexOf(': ');
	if (colon > 0 && colon + 2 < text.length) {
		const label = exact(locale, text.slice(0, colon));
		const rest = translateRibbonText(locale, text.slice(colon + 2));
		if (label !== undefined) return `${label}: ${rest}`;
	}
	const sentences = splitSentences(text);
	if (sentences && sentences.length > 1) {
		const parts = sentences.map((sentence) => exact(locale, sentence.trim()));
		if (parts.every((part) => part !== undefined)) return parts.join(' ');
	}
	return text;
}
