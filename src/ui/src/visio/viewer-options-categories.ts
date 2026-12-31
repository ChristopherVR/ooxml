import { accessibilityCategory } from '../dialog/options-accessibility';
import { proofingCategory } from '../dialog/options-proofing';
import { recoveryControls } from '../files/recovery-options';
import { personalizeSection, userInterfaceSection } from '../controls-chrome';
import type {
	OfficeOptionCategory,
	OfficeOptionControl,
	OfficeOptionSection,
	OptionsContext,
} from '../controls';
import { DISPLAY_LANGUAGES, MAX_UNDO_LEVELS, QUICK_ACCESS_COMMANDS } from './viewer-behaviour';
import { visioTrustCategory } from './viewer-options-trust';
import { addInOptionsCategory } from '../dialog/options-add-ins';
import { sharedOptionText, translateRibbonText, type VisioLocale } from './ribbon-locale';

export { MAX_UNDO_LEVELS };

const visio: OptionsContext = { product: 'Visio', t: (text) => text };
const disabled = (reason: string) => ({ disabled: `Not available. ${reason}` });
const visioProofing = (locale: VisioLocale = 'en'): OfficeOptionCategory =>
	proofingCategory(
		{ ...visio, t: (text) => sharedOptionText(locale, text) },
		{ commonTypos: false, symbols: false },
		{ key: 'checkSpelling', info: "Uses your browser's spell checker while you edit." },
	);

function dataCategory(locale: VisioLocale = 'en'): OfficeOptionCategory {
	const t = (text: string) => translateRibbonText(locale, text);
	return {
		id: 'data',
		label: t('Data'),
		sections: [
			{
				id: 'data-import',
				title: t('External Data Window'),
				controls: [
					{
						kind: 'toggle',
						key: 'showExternalDataAfterImport',
						label: t('Open the External Data window after import'),
						info: t('Applies to Quick Import and Custom Import.'),
					},
				],
			},
		],
	};
}

/** Visio's own ScreenTip setting, which General and Accessibility both offer. */
const VISIO_SCREEN_TIPS: OfficeOptionControl = {
	kind: 'select',
	key: 'screenTips',
	label: 'ScreenTip style',
	info: 'Applies to the ribbon. Commands that are not available always say why.',
	choices: [
		{ value: 'descriptions', label: 'Show ScreenTips with shortcut keys' },
		{ value: 'plain', label: "Don't show shortcut keys in ScreenTips" },
		{ value: 'off', label: "Don't show ScreenTips" },
	],
};

const visioAccessibility = (locale: VisioLocale = 'en'): OfficeOptionCategory =>
	accessibilityCategory(
		{ ...visio, t: (text) => sharedOptionText(locale, text) },
		{ screenTips: VISIO_SCREEN_TIPS },
	);

/** Office's User Interface options, with the ones this viewer honours switched on. */
function visioUserInterface(): OfficeOptionSection {
	const section = userInterfaceSection(visio);
	return {
		...section,
		controls: section.controls.map((control): OfficeOptionControl => {
			if (control.key === 'miniToolbar') {
				const { disabled: _off, ...rest } = control;
				return {
					...rest,
					info: 'Shows text formatting beside the shape when you right-click it or select text in it.',
				};
			}
			if (control.key === 'livePreview') {
				const { disabled: _off, ...rest } = control;
				return {
					...rest,
					info: 'Hovering a style or theme in a gallery shows it on the drawing before you apply it.',
				};
			}
			if (control.key === 'screenTipStyle') return VISIO_SCREEN_TIPS;
			return control;
		}),
	};
}

const toggles = (
	prefix: 'tab' | 'qat',
	entries: readonly (readonly [string, string])[],
): OfficeOptionControl[] =>
	entries.map(([id, label]) => ({ kind: 'toggle', key: `${prefix}-${id}`, label }));

/**
 * Visio's File > Options categories, in Visio's order, built from the shared Office categories.
 * User name and Initials (the local profile, also the identity in a shared session) and Office
 * Theme (the status bar's look) are honoured, and so is everything below that says so by being
 * enabled: ScreenTips, the Mini Toolbar, Live Preview, undo levels, text auto-size, spelling, the
 * display language and which ribbon tabs and Quick Access Toolbar commands are shown. A setting the
 * viewer cannot honour is shown disabled with the reason.
 */
export const VISIO_OPTION_CATEGORIES: readonly OfficeOptionCategory[] = [
	{
		id: 'general',
		label: 'General',
		description: 'General options for working with Visio.',
		sections: [
			visioUserInterface(),
			personalizeSection(
				visio,
				[
					{ kind: 'text', key: 'userName', label: 'User name', maxLength: 64 },
					{ kind: 'text', key: 'userInitials', label: 'Initials', maxLength: 2 },
					{
						kind: 'select',
						key: 'officeTheme',
						label: 'Office Theme',
						info: 'Colorful gives the status bar the Visio colour, White keeps it neutral and Black is the dark theme.',
						choices: [
							{ value: 'colorful', label: 'Colorful' },
							{ value: 'neutral', label: 'White' },
							{ value: 'dark', label: 'Black' },
						],
					},
				],
				'Stored on this device only. Shared sessions show this name to others.',
			),
		],
	},
	visioProofing(),
	dataCategory(),
	{
		id: 'save',
		label: 'Save',
		description: 'Customize how drawings are saved.',
		sections: [
			{
				id: 'save-drawings',
				title: 'Save drawings',
				description:
					'Keep a recovery copy of unsaved changes on this device. Reopen the same file to restore it.',
				controls: [
					{
						kind: 'select',
						key: 'defaultFormat',
						label: 'Save files in this format',
						choices: [{ value: 'vsdx', label: 'Visio Drawing (*.vsdx)' }],
						...disabled('Drawings are always saved as .vsdx.'),
					},
					...recoveryControls(visio.t),
					{
						kind: 'text',
						key: 'defaultLocation',
						label: 'Default local file location',
						...disabled('Your browser saves downloads to its own folder.'),
					},
				],
			},
		],
	},
	{
		id: 'language',
		label: 'Language',
		description: 'Set the Office Language Preferences.',
		sections: [
			{
				id: 'display',
				title: 'Choose Display Language',
				description:
					'The ribbon and its commands are translated. Dialogs and panes stay in English for now.',
				controls: [
					{
						kind: 'select',
						key: 'displayLanguage',
						label: 'Display language',
						info: 'Leave it on the page language to follow the page or the browser.',
						choices: [
							{ value: '', label: 'Use the page or browser language' },
							...DISPLAY_LANGUAGES.map(([value, label]) => ({ value, label })),
						],
					},
				],
			},
		],
	},
	visioAccessibility(),
	{
		id: 'advanced',
		label: 'Advanced',
		description: 'Advanced options for working with Visio.',
		sections: [
			{
				id: 'editing',
				title: 'Editing options',
				controls: [
					{
						kind: 'number',
						key: 'undoLevels',
						label: 'Number of undo levels',
						min: 1,
						max: MAX_UNDO_LEVELS,
						info: 'Each step keeps a copy of the drawing, so very large drawings may keep fewer.',
					},
					{
						kind: 'toggle',
						key: 'autoSizeText',
						label: 'Auto-size text while editing',
						info: 'The text box grows with the text when it is taller than the shape. Off, it keeps the size of the shape and scrolls.',
					},
				],
			},
		],
	},
	{
		id: 'ribbon',
		label: 'Customize Ribbon',
		description: 'Customize the Ribbon.',
		// The tabs are listed by the shared customizer (`viewer-ribbon-layout.ts`).
		sections: [],
		custom: true,
	},
	{
		id: 'qat',
		label: 'Quick Access Toolbar',
		description: 'Customize the Quick Access Toolbar.',
		sections: [
			{
				id: 'commands',
				title: 'Commands shown on the toolbar',
				controls: toggles('qat', QUICK_ACCESS_COMMANDS),
			},
		],
	},
	addInOptionsCategory('en', visio.t),
	visioTrustCategory(),
];

/**
 * The categories for a display language and the host's font download decision: the Trust
 * Center is rebuilt in that language and locked when the host set `googleFonts`.
 */
export function visioOptionCategories(
	locale: VisioLocale,
	fontDownloadsLocked?: boolean,
	manageAddIns?: () => void,
	macrosDisabled = false,
): readonly OfficeOptionCategory[] {
	return VISIO_OPTION_CATEGORIES.map((category) => {
		if (category.id === 'add-ins')
			return addInOptionsCategory(
				locale,
				(text) => translateRibbonText(locale, text),
				manageAddIns,
			);
		if (category.id === 'trust')
			return visioTrustCategory(locale, fontDownloadsLocked, macrosDisabled);
		if (category.id === 'proofing') return visioProofing(locale);
		if (category.id === 'data') return dataCategory(locale);
		if (category.id === 'accessibility') return visioAccessibility(locale);
		return category;
	});
}
