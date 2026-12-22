import { optionText, type OptionsContext } from './options-categories';
import type { SpellingProvider } from 'ooxml-core/embedding';
import { normalizeLocale } from 'ooxml-core/i18n';
import type {
	OfficeOptionCategory,
	OfficeOptionControl,
	OfficeOptionSection,
} from './options-dialog';

const RULE_LABELS = {
	commonTypos: 'Correct common English typos',
	symbols: 'Replace text shortcuts with symbols',
	smartQuotes: 'Replace straight quotes with smart quotes',
	dashes: 'Replace hyphens with dashes',
	fractions: 'Replace fractions with fraction characters',
	autoLists: 'Start bulleted and numbered lists automatically',
};

const DICTIONARY_LABEL = {
	en: 'Custom Dictionary...',
	fr: 'Dictionnaire personnel...',
	de: 'Benutzerwörterbuch...',
	es: 'Diccionario personalizado...',
	'zh-CN': '自定义词典...',
	ja: 'ユーザー辞書...',
	ko: '사용자 지정 사전...',
} as const;
const LOCALES = ['en', 'fr', 'de', 'es', 'zh-CN', 'ja', 'ko'] as const;

/** The Custom Dictionary button; none when the host's service keeps no list of added words. */
export const customDictionaryAction = (
	locale: string,
	spelling: SpellingProvider | undefined,
	run: (() => void) | undefined,
): OfficeOptionSection['action'] =>
	spelling?.userWords && run
		? { label: DICTIONARY_LABEL[normalizeLocale(locale, LOCALES, 'en')], run }
		: undefined;

export function proofingCategory(
	context: OptionsContext,
	settings: Readonly<Partial<Record<keyof typeof RULE_LABELS, boolean>>>,
	spelling: { key: string; info: string },
	/** Opens the user's dictionary, when the host's spelling service has one. */
	dictionary?: OfficeOptionSection['action'],
): OfficeOptionCategory {
	const { t } = context;
	const controls: OfficeOptionControl[] = Object.entries(RULE_LABELS)
		.filter(([key]) => Object.hasOwn(settings, key))
		.map(([key, label]) => ({ kind: 'toggle', key, label: t(label) }));
	return {
		id: 'proofing',
		label: t('Proofing'),
		description: optionText(context, 'Change how {product} corrects and formats your text.'),
		sections: [
			{
				id: 'autocorrect',
				title: t('AutoCorrect'),
				controls,
			},
			{
				id: 'spelling',
				title: t('Spelling'),
				...(dictionary ? { action: dictionary } : {}),
				controls: [
					{
						kind: 'toggle',
						key: spelling.key,
						label: t('Check spelling as you type'),
						info: t(spelling.info),
					},
				],
			},
		],
	};
}
