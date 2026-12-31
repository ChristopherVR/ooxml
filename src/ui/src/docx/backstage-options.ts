import {
	defineOptionsDialog,
	optionsLabels,
	optionText,
	personalizeSection,
	unavailableCategory,
	userInterfaceSection,
} from '../controls-chrome';
import type {
	OfficeOptionCategory,
	OfficeOptionControl,
	OfficeOptionValues,
	OptionsContext,
} from '../controls';
import {
	ACCESSIBILITY_DEFAULTS,
	accessibilityPreferences,
	applyAccessibilityOptions,
} from '../chrome/accessibility-preferences';
import { accessibilityCategory } from '../dialog/options-accessibility';
import { customDictionaryAction, proofingCategory, spellingInfo } from '../dialog/options-proofing';
import {
	WORD_PROOFING_DEFAULTS,
	isWordProofingKey,
	type DocumentProofingOptions,
	type WordProofingOptions,
} from './proofing-options';
import { DEFAULT_RECOVERY_OPTIONS, recoveryCategory } from '../files/recovery-options';
import {
	arrangeRibbon,
	EMPTY_RIBBON_LAYOUT,
	readRibbonLayout,
	writeRibbonLayout,
	type RibbonLayout,
} from './ribbon-layout';
import { addInOptionsCategory } from '../dialog/options-add-ins';
import { trustCategory } from './backstage-trust';
import type { BackstageHandlers } from './backstage-pages';
import {
	createQuickAccessPreferences,
	QUICK_ACCESS_DEFAULTS,
	type QuickAccessPreferences,
} from '../chrome/quick-access';
import { quickAccessCategory } from '../dialog/quick-access-options';
import {
	DEFAULT_RECIPIENT_DELIMITER,
	RECIPIENT_DELIMITERS,
	readRecipientDelimiter,
	writeRecipientDelimiter,
} from './mailings/recipient-preferences';

export interface BackstageOptions extends Partial<WordProofingOptions>, DocumentProofingOptions {
	locale: string;
	theme: string;
	author: string;
	showRuler?: boolean;
	showMarks?: boolean;
	/** Advanced > Show document content > Show bookmarks. */
	showBookmarks?: boolean;
	showThumbnails?: boolean;
	/** General > Enable Live Preview: picture galleries show an entry on the picture. */
	livePreview?: boolean;
	/** Display > Printing options: fields update before printing and PDF export. */
	updateFieldsBeforePrint?: boolean;
	/** Trust Center: download missing fonts (the host's value when it set one). */
	allowFontDownloads?: boolean;
	/** The host's `googleFonts` decides the toggle, which is then read-only. */
	fontDownloadsLocked?: boolean;
}
export type BackstageOptionKey = keyof BackstageOptions;

const LANGUAGES: ReadonlyArray<readonly [string, string]> = [
	['en', 'English'],
	['fr', 'Français'],
	['de', 'Deutsch'],
	['es', 'Español'],
	['zh-CN', '简体中文'],
	['ja', '日本語'],
	['ko', '한국어'],
];
const BOOLEAN_KEYS: readonly BackstageOptionKey[] = [
	...Object.keys(WORD_PROOFING_DEFAULTS).filter(isWordProofingKey),
	'hideSpellingErrors',
	'hideGrammaticalErrors',
	'showRuler',
	'showMarks',
	'showBookmarks',
	'showThumbnails',
	'livePreview',
	'updateFieldsBeforePrint',
	'allowFontDownloads',
];
const KEYS: readonly BackstageOptionKey[] = ['locale', 'theme', 'author', ...BOOLEAN_KEYS];

type OptionsDialog = HTMLElement & {
	categories: readonly OfficeOptionCategory[];
	values: OfficeOptionValues;
	defaults: OfficeOptionValues | null;
	labels: ReturnType<typeof optionsLabels>;
	category: string;
	show(): void;
};

export interface WordOptions {
	readonly element: HTMLElement;
	/** Opens File > Options on a category (General when unset). */
	show(category?: string): void;
	/** Rebuilds the text after the display language changed. */
	relocalize(): void;
}

/** Adds the settings the document itself keeps to Options > Proofing. */
function withDocumentProofing(
	category: OfficeOptionCategory,
	controls: OfficeOptionCategory['sections'][number]['controls'],
	t: (text: string) => string,
): OfficeOptionCategory {
	if (!controls.length) return category;
	const section = { id: 'document-proofing', title: t('Exceptions for this document'), controls };
	return { ...category, sections: [...category.sections, section] };
}

/** Word's File > Options: the categories of Word Options over the editor's real settings. */
function wordCategories(
	context: OptionsContext,
	current: BackstageOptions,
	quickAccess: QuickAccessPreferences,
	handlers: BackstageHandlers,
): OfficeOptionCategory[] {
	const { t } = context;
	const toggle = (key: BackstageOptionKey, label: string) =>
		current[key] === undefined ? [] : [{ kind: 'toggle' as const, key, label: t(label) }];
	const theme: OfficeOptionControl = {
		kind: 'select',
		key: 'theme',
		label: t('Office Theme'),
		choices: [
			{ value: 'auto', label: t('Automatic') },
			{ value: 'light', label: t('Light') },
			{ value: 'dark', label: t('Dark') },
		],
	};
	const display = [
		{
			id: 'page',
			title: t('Page display options'),
			controls: [...toggle('showRuler', 'Ruler'), ...toggle('showThumbnails', 'Page thumbnails')],
		},
		{
			id: 'marks',
			title: t('Formatting marks'),
			controls: toggle('showMarks', 'Show paragraph marks'),
		},
		{
			id: 'printing',
			title: t('Printing options'),
			controls: toggle('updateFieldsBeforePrint', 'Update fields before printing'),
		},
	].filter((section) => section.controls.length);
	const content = toggle('showBookmarks', 'Show bookmarks');
	return [
		{
			id: 'general',
			label: t('General'),
			description: optionText(context, 'General options for working with {product}.'),
			sections: [
				userInterfaceSection(context, {
					livePreview:
						current.livePreview === undefined
							? undefined
							: t('Enable Live Preview for this session'),
				}),
				personalizeSection(
					context,
					[{ kind: 'text', key: 'author', label: t('User name'), maxLength: 64 }, theme],
					t(
						'Your user name is kept on this device for every Office app. The theme applies to this editor.',
					),
				),
			],
		},
		{
			id: 'display',
			label: t('Display'),
			description: t('Change how document content is displayed on the screen.'),
			sections: display,
			...(display.length
				? {}
				: { disabled: t('Not available yet. The editing behaviour is fixed.') }),
		},
		withDocumentProofing(
			proofingCategory(
				context,
				WORD_PROOFING_DEFAULTS,
				{
					key: 'spellCheck',
					info: spellingInfo(current.locale, handlers.customization().proofing),
				},
				customDictionaryAction(
					current.locale,
					handlers.customization().proofing.spelling,
					handlers.customDictionary,
				),
			),
			[
				...toggle('hideSpellingErrors', 'Hide spelling errors in this document only'),
				...toggle('hideGrammaticalErrors', 'Hide grammar errors in this document only'),
			],
			t,
		),
		recoveryCategory(t),
		{
			id: 'data',
			label: t('Data'),
			description: t('Choose how Word reads CSV recipient lists for mail merge.'),
			sections: [
				{
					id: 'mail-merge',
					title: t('Mail Merge'),
					controls: [
						{
							kind: 'select',
							key: 'recipientCsvDelimiter',
							label: t('CSV field separator'),
							choices: RECIPIENT_DELIMITERS.map(({ value, label }) => ({
								value,
								label: t(label),
							})),
						},
					],
				},
			],
		},
		{
			id: 'language',
			label: t('Language'),
			description: t('Set the Office Language Preferences.'),
			sections: [
				{
					id: 'display-language',
					title: t('Office display language'),
					description: t('Choose the language for menus, buttons and messages.'),
					controls: [
						{
							kind: 'select',
							key: 'locale',
							label: t('Display language'),
							choices: LANGUAGES.map(([value, label]) => ({ value, label })),
						},
					],
				},
			],
		},
		accessibilityCategory(context, { theme }),
		content.length
			? {
					id: 'advanced',
					label: t('Advanced'),
					description: optionText(context, 'Advanced options for working with {product}.'),
					sections: [{ id: 'content', title: t('Show document content'), controls: content }],
				}
			: unavailableCategory(context, 'advanced'),
		{
			id: 'ribbon',
			label: t('Customize Ribbon'),
			description: t('Customize the Ribbon and keyboard shortcuts.'),
			sections: [],
			custom: true,
		},
		quickAccessCategory(t, quickAccess),
		addInOptionsCategory(current.locale, t, handlers.manageAddIns),
		trustCategory(context, current, handlers.macrosDisabled?.() ?? false),
	];
}

function dialogValues(current: BackstageOptions): OfficeOptionValues {
	const values: OfficeOptionValues = {
		locale: current.locale,
		theme: current.theme === 'light' || current.theme === 'dark' ? current.theme : 'auto',
		author: current.author,
		recipientCsvDelimiter: readRecipientDelimiter(),
	};
	for (const key of BOOLEAN_KEYS) {
		const value =
			current[key] ?? (isWordProofingKey(key) ? WORD_PROOFING_DEFAULTS[key] : undefined);
		if (value !== undefined) values[key] = value;
	}
	return values;
}

/**
 * The shared Options dialog filled with Word's settings. OK applies the edited values through
 * `handlers.setOption`; Customize Ribbon applies as it is edited and Cancel puts the ribbon back.
 */
export function createWordOptions(
	handlers: BackstageHandlers,
	t: (text: string) => string,
): WordOptions {
	defineOptionsDialog();
	const element = document.createElement('office-ui-options-dialog') as OptionsDialog;
	element.className = 'dve-options';
	const ribbon = document.createElement('div');
	ribbon.slot = 'pane-ribbon';
	ribbon.className = 'dve-options-ribbon';
	element.append(ribbon);
	const context: OptionsContext = { product: 'Word', t };
	const quickAccess =
		handlers.quickAccess ??
		createQuickAccessPreferences(
			element.ownerDocument,
			'docx',
			(command) => command.kind === 'file' && handlers.customization().fileCommands.has(command.id),
		);
	let hiddenOnOpen: readonly string[] = [];
	let layoutOnOpen: RibbonLayout = EMPTY_RIBBON_LAYOUT;
	const build = () => {
		const current = handlers.options();
		element.setAttribute('heading', t('Options'));
		element.labels = optionsLabels(context);
		element.categories = wordCategories(context, current, quickAccess, handlers);
		element.values = {
			...dialogValues(current),
			...accessibilityPreferences(),
			...handlers.recovery?.options,
			...quickAccess.values,
		};
		// Reset reader settings. A font download setting the host decides is outside this reset.
		element.defaults = {
			...DEFAULT_RECOVERY_OPTIONS,
			...QUICK_ACCESS_DEFAULTS,
			theme: 'auto',
			recipientCsvDelimiter: DEFAULT_RECIPIENT_DELIMITER,
			...WORD_PROOFING_DEFAULTS,
			...ACCESSIBILITY_DEFAULTS,
			...Object.fromEntries(
				BOOLEAN_KEYS.filter(
					(key) =>
						!isWordProofingKey(key) &&
						current[key] !== undefined &&
						!(key === 'allowFontDownloads' && current.fontDownloadsLocked),
				).map((key) => [key, false]),
			),
		};
	};
	element.addEventListener('office-options-change', (event) => {
		const { values, changed } = (
			event as CustomEvent<{ values: OfficeOptionValues; changed: string[] }>
		).detail;
		handlers.recovery?.apply(values, changed);
		applyAccessibilityOptions(values, changed);
		for (const key of KEYS) if (changed.includes(key)) handlers.setOption(key, String(values[key]));
		if (changed.includes('recipientCsvDelimiter'))
			writeRecipientDelimiter(values.recipientCsvDelimiter);
		if (quickAccess.apply(values, changed)) handlers.refreshQuickAccess?.();
		build();
	});
	element.addEventListener('office-options-cancel', () => {
		const ribbon = handlers.ribbon();
		if (JSON.stringify(layoutOnOpen) !== JSON.stringify(readRibbonLayout()))
			if (ribbon) arrangeRibbon(ribbon, layoutOnOpen);
			else writeRibbonLayout(layoutOnOpen);
		if (hiddenOnOpen.join() !== handlers.hiddenActions().join())
			handlers.setHiddenActions([...hiddenOnOpen]);
	});
	// The dialog hands focus back to the editor's host; the File button is where it belongs.
	for (const name of ['office-options-change', 'office-options-cancel'])
		element.addEventListener(name, () => setTimeout(() => handlers.close(), 0));
	return {
		element,
		show(category = 'general') {
			build();
			hiddenOnOpen = [...handlers.hiddenActions()];
			layoutOnOpen = readRibbonLayout();
			// The Customize Ribbon pane loads when the dialog opens; it is not part of the editor's start.
			ribbon.replaceChildren();
			void import('./backstage-customize').then(({ renderCustomizeRibbon }) =>
				renderCustomizeRibbon(ribbon, handlers, handlers.options().locale),
			);
			element.category = category;
			element.show();
		},
		relocalize: build,
	};
}
