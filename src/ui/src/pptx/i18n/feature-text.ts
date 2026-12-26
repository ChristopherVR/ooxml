/**
 * The texts of a feature that loads on demand. They come with it, English inside and any other
 * language when it is first needed, so the dictionaries every viewer loads do not grow.
 *
 * @module i18n/feature-text
 */
import { normalizeOfficeLocale, type OfficeLocale } from 'ooxml-core/i18n';

type Strings<Key extends string> = Readonly<Record<Key, string>>;
type Values = Readonly<Record<string, string | number>>;

export interface FeatureText<Key extends string> {
	/** The language of the texts, for a `lang` attribute. */
	readonly lang: OfficeLocale;
	t(key: Key, values?: Values): string;
}

export async function loadFeatureText<Key extends string>(
	locale: string | undefined,
	english: Strings<Key>,
	languages: Record<Exclude<OfficeLocale, 'en'>, () => Promise<{ strings: Strings<Key> }>>,
): Promise<FeatureText<Key>> {
	let lang = normalizeOfficeLocale(locale);
	let strings = english;
	if (lang !== 'en') {
		try {
			({ strings } = await languages[lang]());
		} catch {
			// Offline, say: English is better than no feature.
			lang = 'en';
		}
	}
	return {
		lang,
		t: (key, values = {}) =>
			strings[key].replaceAll(/\{(\w+)\}/gu, (hole, name: string) => String(values[name] ?? hole)),
	};
}
