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
	'Toolbar appearance': 'Toolbar appearance',
	'Show Quick Access Toolbar': 'Show Quick Access Toolbar',
	'Toolbar position': 'Toolbar position',
	'Above the Ribbon': 'Above the Ribbon',
	'Below the Ribbon': 'Below the Ribbon',
	'Show command labels': 'Show command labels',
	'Toolbar commands': 'Toolbar commands',
	'Commands on the toolbar': 'Commands on the toolbar',
	Add: 'Add',
	'Available commands': 'Available commands',
	'Remove {command}': 'Remove {command}',
	'Move {command} up': 'Move {command} up',
	'Move {command} down': 'Move {command} down',
	'No commands on the toolbar.': 'No commands on the toolbar.',
	'View and manage Microsoft Office Add-ins.': 'View and manage Microsoft Office Add-ins.',
	'Help keep your documents safe and your computer secure and healthy.':
		'Help keep your documents safe and your computer secure and healthy.',
	'User Interface options': 'User Interface options',
	'Show Mini Toolbar on selection': 'Show Mini Toolbar on selection',
	'Enable Live Preview': 'Enable Live Preview',
	"Don't show feature descriptions in ScreenTips": "Don't show feature descriptions in ScreenTips",
	"Don't show ScreenTips": "Don't show ScreenTips",
	'Commands that are not available always say why.':
		'Commands that are not available always say why.',
	'Application display options': 'Application display options',
	'Show shortcut keys in ScreenTips': 'Show shortcut keys in ScreenTips',
	'Show function ScreenTips': 'Show function ScreenTips',
	'Lists the arguments while you type a formula.': 'Lists the arguments while you type a formula.',
	'Reduce motion': 'Reduce motion',
	'Turns off animations and smooth scrolling. Your device setting also applies.':
		'Turns off animations and smooth scrolling. Your device setting also applies.',
	'Use a thicker keyboard focus outline': 'Use a thicker keyboard focus outline',
	'Worksheet display options': 'Worksheet display options',
	'Highlight the row and column of the active cell':
		'Highlight the row and column of the active cell',
	'Screen reader options': 'Screen reader options',
	'Choose what is read with the address and value of a cell.':
		'Choose what is read with the address and value of a cell.',
	'Read the table column header': 'Read the table column header',
	'Read the formula': 'Read the formula',
	'Read the comment': 'Read the comment',
	'Accessibility Checker': 'Accessibility Checker',
	'These settings are kept on this device.': 'These settings are kept on this device.',
	'Keep accessibility checker running while I work':
		'Keep accessibility checker running while I work',
	'The status bar shows the result. Select it to see what needs attention.':
		'The status bar shows the result. Select it to see what needs attention.',
	'Feedback options': 'Feedback options',
	'Provide feedback with sound': 'Provide feedback with sound',
	'Plays a short tone when a file is saved or something goes wrong.':
		'Plays a short tone when a file is saved or something goes wrong.',
	'Sound Scheme': 'Sound Scheme',
	Modern: 'Modern',
	Classic: 'Classic',
	'Accessibility: Good to go': 'Accessibility: Good to go',
	'Accessibility: Investigate': 'Accessibility: Investigate',
	'Show the accessibility results': 'Show the accessibility results',
	'Your user name is kept on this device for every Office app. The theme applies to this editor.':
		'Your user name is kept on this device for every Office app. The theme applies to this editor.',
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
	AutoRecover: 'AutoRecover',
	'Save AutoRecover information': 'Save AutoRecover information',
	'Minutes between AutoRecover saves': 'Minutes between AutoRecover saves',
	'Keep a recovery copy of unsaved changes on this device. Reopen the same file to restore it.':
		'Keep a recovery copy of unsaved changes on this device. Reopen the same file to restore it.',
	'Recover unsaved changes': 'Recover unsaved changes',
	'A copy of {name} with unsaved changes was kept on this device on {time}. Restore it?':
		'A copy of {name} with unsaved changes was kept on this device on {time}. Restore it?',
	'Keep for later': 'Keep for later',
	Discard: 'Discard',
	Restore: 'Restore',
	'Restored {name}. Save to keep your changes.': 'Restored {name}. Save to keep your changes.',
	'Discarded the kept copy of {name}.': 'Discarded the kept copy of {name}.',
	'The kept copy could not be restored.': 'The kept copy could not be restored.',
	'Reopen the file to restore the recovery copy.': 'Reopen the file to restore the recovery copy.',
	'Not available yet. The editing behaviour is fixed.':
		'Not available yet. The editing behaviour is fixed.',
	'Not available yet. The ribbon layout is fixed.':
		'Not available yet. The ribbon layout is fixed.',
	'Not available yet. The display language is fixed.':
		'Not available yet. The display language is fixed.',
};
