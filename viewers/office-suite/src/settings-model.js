/**
 * The suite's Settings as data for the shared `office-ui-options-dialog`, in the arrangement of
 * PowerPoint's File > Options: a category rail, a headline, small section titles and rows. Pure,
 * so it is tested without a DOM. The panes the rows cannot express (appearance cards, fonts,
 * privacy, assistant) are slots that `settings-dialog.js` fills.
 */
import { CORNERS, DEFAULT_SETTINGS, LOCALES } from './settings.js';

/** Slot of a block under a section's rows. */
export const blockSlot = (name) => `block-${name}`;

const toggle = (key, label, info) => ({ kind: 'toggle', key, label, ...(info ? { info } : {}) });

const wordDesignLabels = {
	en: [
		'Word',
		'Remember my Word design',
		'Keep your default design and custom colour and font schemes on this device.',
	],
	de: [
		'Word',
		'Mein Word-Design speichern',
		'Das Standarddesign und benutzerdefinierte Farb- und Schriftartenschemas auf diesem Gerät speichern.',
	],
	es: [
		'Word',
		'Recordar mi diseño de Word',
		'Guarda el diseño predeterminado y las combinaciones personalizadas de colores y fuentes en este dispositivo.',
	],
	fr: [
		'Word',
		'Mémoriser ma conception Word',
		'Conserve la conception par défaut et les jeux personnalisés de couleurs et de polices sur cet appareil.',
	],
	'zh-CN': ['Word', '记住我的 Word 设计', '在此设备上保存默认设计和自定义颜色及字体方案。'],
	ja: [
		'Word',
		'Word のデザインを記憶する',
		'既定のデザインとユーザー設定の配色およびフォント パターンをこのデバイスに保持します。',
	],
	ko: [
		'Word',
		'내 Word 디자인 기억',
		'기본 디자인과 사용자 지정 색 및 글꼴 구성표를 이 장치에 보관합니다.',
	],
};

/**
 * The categories. `profileName` fills the user name hint; `assistant` adds the Assistant
 * category when the deployment's policy turns the assistant on.
 */
export function settingsCategories({ profileName = '', assistant = false, locale = 'en' } = {}) {
	const [wordTitle, wordLabel, wordHelp] = wordDesignLabels[locale] ?? wordDesignLabels.en;
	const categories = [
		{
			id: 'general',
			label: 'General',
			description: 'General options for working with OOXML Office.',
			sections: [
				{
					id: 'personalize',
					title: 'Personalize your copy of OOXML Office',
					controls: [
						{
							kind: 'text',
							key: 'authorName',
							label: 'User name',
							maxLength: 80,
							info: `The author of the comments and tracked changes you add in Word, Excel, PowerPoint and Visio. Leave it blank to use the name of your profile or signed-in account${profileName ? ` (${profileName})` : ''}.`,
						},
					],
				},
				{
					id: 'appearance',
					title: 'Appearance',
					description:
						'Colours the workspace and every open app. Documents keep their own colours.',
					controls: [
						{
							kind: 'select',
							key: 'corners',
							label: 'Corner style',
							choices: Object.entries(CORNERS).map(([value, { label }]) => ({ value, label })),
						},
						toggle(
							'reduceMotion',
							'Reduce motion',
							'Turns off the workspace transitions and the theme cross-fade. Your device setting for reduced motion is always honoured.',
						),
					],
					slot: blockSlot('appearance'),
				},
				{
					id: 'word-design',
					title: wordTitle,
					controls: [toggle('rememberWordDesign', wordLabel, wordHelp)],
				},
				{
					id: 'startup',
					title: 'Opening Office',
					controls: [
						toggle(
							'showStart',
							'Show the start screen',
							'Turn off to go straight to your browser workspace.',
						),
						toggle(
							'restoreTabs',
							'Reopen the documents from last time',
							'Brings back the tabs that were open. The one you were working on opens; the others load when you choose them. Opening a file or a link goes there first.',
						),
					],
				},
				{
					id: 'closing',
					title: 'Leaving the app',
					controls: [toggle('confirmClose', 'Warn me before leaving with unsaved changes')],
				},
				{
					id: 'keyboard',
					title: 'Keyboard',
					controls: [toggle('searchShortcut', 'Press / to jump to search')],
				},
			],
		},
		{
			id: 'view',
			label: 'View',
			description: 'Choose what the apps show around your documents.',
			sections: [
				{
					id: 'layout',
					title: 'Layout',
					description:
						'Simple view shows the document under one short command bar and keeps the ribbon a click away. Open documents change at once and keep their edits and undo history.',
					controls: [
						{
							kind: 'select',
							key: 'layout',
							label: 'Around a document',
							choices: [
								{ value: 'office', label: "Each app's ribbon" },
								{ value: 'simple', label: 'Simple view' },
							],
						},
						{
							kind: 'select',
							key: 'ribbonDisplay',
							label: 'PowerPoint ribbon',
							info: "PowerPoint's Ribbon Display Options. The menu at the right end of its tab row changes the same setting; Word, Excel and Visio collapse from the chevron in their own ribbon.",
							choices: [
								{ value: 'always', label: 'Always show ribbon' },
								{ value: 'tabs', label: 'Show tabs only' },
							],
						},
					],
				},
				{
					id: 'chrome',
					title: 'Show',
					description:
						'Open documents change at once where the app allows it; the rest follow the next time you open a document.',
					controls: [
						toggle(
							'showRibbon',
							'Ribbon',
							'Word, Excel, PowerPoint and Visio. Simple view hides it whatever this says.',
						),
						toggle('showWordThumbnails', 'Page thumbnails', 'Word shows pages in Print Layout.'),
						toggle('showThumbnails', 'Slide thumbnails', 'PowerPoint.'),
						toggle('showFormulaBar', 'Formula bar', 'Excel.'),
					],
				},
				{
					id: 'units',
					title: 'Measurement',
					controls: [
						{
							kind: 'select',
							key: 'measurementUnit',
							label: 'Ruler units',
							info: 'PowerPoint rulers and guides.',
							choices: [
								{ value: 'inches', label: 'Inches' },
								{ value: 'centimetres', label: 'Centimetres' },
							],
						},
					],
				},
			],
		},
		{
			id: 'language',
			label: 'Language',
			description: 'Set the language of the apps.',
			sections: [
				{
					id: 'display',
					title: 'Display language',
					description:
						'Menus, ribbons, dialogs and messages in Word, Excel, PowerPoint and Visio. The workspace around them is in English for now.',
					controls: [
						{
							kind: 'select',
							key: 'locale',
							label: 'Display language',
							choices: [
								{ value: 'auto', label: "Each app's own choice" },
								...LOCALES.map(([value, label]) => ({ value, label })),
							],
						},
					],
				},
			],
		},
		{
			id: 'fonts',
			label: 'Fonts',
			description: 'How documents get the fonts they use but this device does not have.',
			sections: [],
			custom: true,
		},
		{
			id: 'privacy',
			label: 'Privacy',
			description: 'What OOXML Office connects to, and what it keeps on this device.',
			sections: [
				{
					id: 'linked',
					title: 'Linked content',
					description:
						'Presentations can link pictures, video and audio from other websites instead of embedding them. Loading them tells those sites that the file was opened. As in Microsoft PowerPoint, nothing is loaded until you choose Enable Content on the security bar of that presentation.',
					controls: [
						toggle(
							'blockExternalContent',
							'Block linked pictures and media in presentations',
							"Off asks in each presentation, or follows PowerPoint's Trust Center if you allowed external content there. On blocks it without asking in every presentation you open next and locks that option.",
						),
					],
				},
			],
			custom: true,
		},
	];
	if (assistant)
		categories.push({
			id: 'assistant',
			label: 'Assistant',
			description: 'The AI assistant beside your documents.',
			sections: [],
			custom: true,
		});
	return categories;
}

/** The dialog's values record: every setting is a primitive already. */
export const settingsValues = (current) => ({ ...current });

/** "Reset all options" puts these back (appearance and fonts are reset beside them). */
export const settingsDefaults = () => ({ ...DEFAULT_SETTINGS });

export const settingsLabels = {
	ok: 'OK',
	cancel: 'Cancel',
	reset: 'Reset all settings',
	categories: 'Settings categories',
	close: 'Close settings',
};
