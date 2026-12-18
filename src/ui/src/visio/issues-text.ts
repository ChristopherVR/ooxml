import { interpolate } from 'ooxml-core/i18n';
import { translateRibbonText, type VisioLocale } from './ribbon-locale';

export type Translate = (text: string, values?: Record<string, string | number>) => string;
type Strings = Readonly<Record<VisioLocale, Readonly<Record<string, string>>>>;

let strings: Strings | undefined;

/** Loads the Issues window's translations; English needs none. */
export async function loadIssuesStrings(locale: VisioLocale): Promise<void> {
	if (locale !== 'en') strings ??= (await import('./locales/issues')).VISIO_ISSUES_STRINGS;
}
/** Whether `locale` reads as itself, not as English. */
export const hasIssuesStrings = (locale: VisioLocale): boolean => locale === 'en' || !!strings;

export const issuesText =
	(locale: VisioLocale): Translate =>
	(text, values = {}) =>
		interpolate(strings?.[locale]?.[text] ?? translateRibbonText(locale, text), values);
