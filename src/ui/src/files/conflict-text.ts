import { normalizeOfficeLocale, type OfficeLocale } from 'ooxml-core/i18n';
import type { MergeOverlapStep } from 'ooxml-core/embedding';
import * as en from './conflict-strings/en';
import type { ConflictStrings, ConflictUiStrings } from './conflict-strings/en';

/** English is bundled with the dialog; any other language is loaded when it is first needed. */
const LANGUAGES: Record<Exclude<OfficeLocale, 'en'>, () => Promise<ConflictStrings>> = {
	fr: () => import('./conflict-strings/fr'),
	es: () => import('./conflict-strings/es'),
	de: () => import('./conflict-strings/de'),
	'zh-CN': () => import('./conflict-strings/zh-CN'),
	ja: () => import('./conflict-strings/ja'),
	ko: () => import('./conflict-strings/ko'),
};

export type ConflictTextKey = keyof ConflictUiStrings;
type Values = Readonly<Record<string, string | number>>;

/** The texts of the conflict dialog in one language, for one storage. */
export interface ConflictText {
	readonly lang: OfficeLocale;
	t(key: ConflictTextKey, values?: Values): string;
	/** Where an overlap is, from the outside in: `Slide 3, Title 1, Text`. */
	place(steps: readonly MergeOverlapStep[]): string;
}

/** What the mergers call a part or a property after its name in the file, and the term for it. */
const FILE_NAMES: ReadonlyMap<string, keyof typeof en.terms> = new Map([
	['app', 'properties'],
	['bg', 'background'],
	['clrMap', 'colors'],
	['contentStatus', 'status'],
	['core properties', 'properties'],
	['creator', 'author'],
	['custom', 'custom properties'],
	['description', 'comments'],
	['fontTable', 'fonts'],
	['keywords', 'tags'],
	['numbering', 'lists'],
	['presentation', 'slide size and order'],
	['presProps', 'properties'],
	['tableStyles', 'table styles'],
	['timing', 'animations'],
	['viewProps', 'view'],
]);

/** The kinds of object that a merger names itself; other names of objects are their own. */
const OBJECT_TERMS: readonly string[] = ['Slicers', 'PivotTables', 'Sparklines', 'link'];
/** A name that says which setting or object it is, and is not text of the document. */
const isTerm = (kind: MergeOverlapStep['kind'], name: string) =>
	OBJECT_TERMS.includes(name) ? kind === 'object' || kind === 'chart' : kind === 'settings';

const fill = (text: string, values: Values) =>
	text.replace(/\{(\w+)\}/gu, (hole, name: string) => String(values[name] ?? hole));

export function conflictText(
	lang: OfficeLocale,
	{ ui, places, terms }: ConflictStrings,
	provider?: string,
): ConflictText {
	const step = ({ kind, number, to, name }: MergeOverlapStep) => {
		// These are known by their name alone, as they are in the application.
		if (name && ['shape', 'sheet', 'cell', 'cells'].includes(kind)) return name;
		// `hasOwn`: a name comes from the file, so it can be any text.
		const term = name && ((kind === 'settings' && FILE_NAMES.get(name)) || name);
		if (term && isTerm(kind, term) && Object.hasOwn(terms, term))
			return terms[term as keyof typeof terms];
		const forms = places[kind];
		const [bare, one, run] =
			typeof forms === 'string' ? [forms, `${forms} {n}`, `${forms} {n}-{to}`] : forms;
		const label =
			number === undefined
				? bare
				: to !== undefined && to > number
					? fill(run, { n: number, to })
					: fill(one, { n: number });
		return name ? `${label} ${name}` : label;
	};
	return {
		lang,
		t: (key, values = {}) => fill(ui[key], { provider: provider || ui.storage, ...values }),
		place: (steps = []) => steps.map(step).join(ui.separator),
	};
}

/** English until a language has loaded; an unreachable translation never blocks a save. */
export async function loadConflictText(
	locale: string | undefined,
	provider?: string,
): Promise<ConflictText> {
	const lang = normalizeOfficeLocale(locale);
	if (lang !== 'en')
		try {
			return conflictText(lang, await LANGUAGES[lang](), provider);
		} catch {
			// Offline, or a new version was deployed since the page opened.
		}
	return conflictText('en', en, provider);
}

export const englishConflictText = conflictText('en', en);
