import { enOptionStrings } from 'ooxml-core/i18n';
import { enTrust } from './en-trust';

/** File > Options: the shared Office option strings plus the Display and Proofing panes of Word. */
export const enOptions = {
	...enOptionStrings,
	...enTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'Choose how Word reads CSV recipient lists for mail merge.',
	'Mail Merge': 'Mail Merge',
	'CSV field separator': 'CSV field separator',
	Comma: 'Comma',
	Semicolon: 'Semicolon',
	Tab: 'Tab',
	'Change how document content is displayed on the screen.':
		'Change how document content is displayed on the screen.',
	'Page display options': 'Page display options',
	'Formatting marks': 'Formatting marks',
	'Show document content': 'Show document content',
	'Show bookmarks': 'Show bookmarks',
	'Printing options': 'Printing options',
	'Update fields before printing': 'Update fields before printing',
};
