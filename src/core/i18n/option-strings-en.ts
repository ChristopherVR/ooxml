/**
 * Display strings of the File > Options dialog that every product shares (category names, the
 * dialog's buttons, the common sections and the reasons a setting is not available). Keys are the
 * English text, so a product merges them into its own dictionary. `{product}` is replaced with
 * the product name (Word, Excel, Visio) by the options builders in `ooxml-ui`.
 */
export type OptionStrings = Record<string, string>;

export const enOptionStrings: OptionStrings = {
	General: 'General',
	Display: 'Display',
	Formulas: 'Formulas',
	Data: 'Data',
	Proofing: 'Proofing',
	AutoCorrect: 'AutoCorrect',
	Spelling: 'Spelling',
	'Check spelling as you type': 'Check spelling as you type',
	"Uses your browser's spell checker while you edit.":
		"Uses your browser's spell checker while you edit.",
	'Correct common English typos': 'Correct common English typos',
	'Replace text shortcuts with symbols': 'Replace text shortcuts with symbols',
	'Replace straight quotes with smart quotes': 'Replace straight quotes with smart quotes',
	'Replace hyphens with dashes': 'Replace hyphens with dashes',
	'Replace fractions with fraction characters': 'Replace fractions with fraction characters',
	'Start bulleted and numbered lists automatically':
		'Start bulleted and numbered lists automatically',
	Save: 'Save',
	Language: 'Language',
	Accessibility: 'Accessibility',
	Advanced: 'Advanced',
	'Customize Ribbon': 'Customize Ribbon',
	'Quick Access Toolbar': 'Quick Access Toolbar',
	'Add-ins': 'Add-ins',
	'Trust Center': 'Trust Center',
	OK: 'OK',
	Cancel: 'Cancel',
	Close: 'Close',
	Categories: 'Categories',
	'Reset all options': 'Reset all options',
	'General options for working with {product}.': 'General options for working with {product}.',
	'Change how {product} corrects and formats your text.':
		'Change how {product} corrects and formats your text.',
	'Customize how documents are saved.': 'Customize how documents are saved.',
	'Set the Office Language Preferences.': 'Set the Office Language Preferences.',
	'Make {product} easier to work with.': 'Make {product} easier to work with.',
	'Advanced options for working with {product}.': 'Advanced options for working with {product}.',
	'Customize the Ribbon and keyboard shortcuts.': 'Customize the Ribbon and keyboard shortcuts.',
	'Customize the Quick Access Toolbar.': 'Customize the Quick Access Toolbar.',
	'View and manage Microsoft Office Add-ins.': 'View and manage Microsoft Office Add-ins.',
	'Help keep your documents safe and your computer secure and healthy.':
		'Help keep your documents safe and your computer secure and healthy.',
	'User Interface options': 'User Interface options',
	'Show Mini Toolbar on selection': 'Show Mini Toolbar on selection',
	'Enable Live Preview': 'Enable Live Preview',
	'ScreenTip style': 'ScreenTip style',
	'Show feature descriptions in ScreenTips': 'Show feature descriptions in ScreenTips',
	'Personalize your copy of Microsoft Office': 'Personalize your copy of Microsoft Office',
	'User name': 'User name',
	'Office Theme': 'Office Theme',
	'Office display language': 'Office display language',
	'Choose the language for menus, buttons and messages.':
		'Choose the language for menus, buttons and messages.',
	'Not available yet. Needs rich text formatting.':
		'Not available yet. Needs rich text formatting.',
	'Not available yet. Styles are applied on click; hover previews are not drawn yet.':
		'Not available yet. Styles are applied on click; hover previews are not drawn yet.',
	'Not available yet. ScreenTips always describe the command.':
		'Not available yet. ScreenTips always describe the command.',
	'Not available yet. Documents are saved to this device; AutoRecover is not kept.':
		'Not available yet. Documents are saved to this device; AutoRecover is not kept.',
	'Not available yet. There are no accessibility settings to change.':
		'Not available yet. There are no accessibility settings to change.',
	'Not available yet. The editing behaviour is fixed.':
		'Not available yet. The editing behaviour is fixed.',
	'Not available yet. The Quick Access Toolbar is fixed.':
		'Not available yet. The Quick Access Toolbar is fixed.',
	'Not available yet. The ribbon layout is fixed.':
		'Not available yet. The ribbon layout is fixed.',
	'Not available yet. The display language is fixed.':
		'Not available yet. The display language is fixed.',
	'Not available. Add-ins and macros are never run.':
		'Not available. Add-ins and macros are never run.',
	'Not available. Documents stay local and active content is never run.':
		'Not available. Documents stay local and active content is never run.',
};
