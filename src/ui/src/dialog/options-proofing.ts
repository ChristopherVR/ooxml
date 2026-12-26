import { optionText, type OptionsContext } from './options-categories';
import type { ProofingProviders, SpellingProvider } from 'ooxml-core/embedding';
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
const HOST_CHECKS = {
	en: 'Checks spelling and grammar with the service that your host supplied. The text goes to that service while you edit.',
	fr: 'Vérifie l’orthographe et la grammaire avec le service fourni par votre hôte. Le texte est envoyé à ce service pendant la saisie.',
	de: 'Prüft Rechtschreibung und Grammatik mit dem Dienst, den Ihr Host bereitstellt. Der Text wird beim Bearbeiten an diesen Dienst gesendet.',
	es: 'Revisa la ortografía y la gramática con el servicio que proporciona su host. El texto se envía a ese servicio mientras edita.',
	'zh-CN': '使用宿主提供的服务检查拼写和语法。编辑时文本会发送到该服务。',
	ja: 'ホストが用意したサービスでスペルと文章を校正します。編集中のテキストはそのサービスに送信されます。',
	ko: '호스트가 제공한 서비스로 맞춤법과 문법을 검사합니다. 편집하는 동안 텍스트가 그 서비스로 전송됩니다.',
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

/** That Check spelling as you type sends the text to the host's services, when it does. */
export const hostSpellingInfo = (
	locale: string,
	{ asYouType, spelling, grammar }: ProofingProviders,
): string | undefined =>
	asYouType && (spelling || grammar)
		? HOST_CHECKS[normalizeLocale(locale, LOCALES, 'en')]
		: undefined;

/** What Check spelling as you type does: the browser's own checker, or the host's services. */
export const spellingInfo = (locale: string, providers: ProofingProviders) =>
	hostSpellingInfo(locale, providers) ?? "Uses your browser's spell checker while you edit.";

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
