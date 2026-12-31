import { optionText, screenTipStyleControl, type OptionsContext } from './options-categories';
import type {
	OfficeOptionCategory,
	OfficeOptionControl,
	OfficeOptionSection,
} from './options-dialog';

/** What a product adds to the settings every Office app has. */
export interface AccessibilityFeatures {
	/** The product's own ScreenTip control, where it keeps that setting itself (Visio). */
	screenTips?: OfficeOptionControl;
	/** Excel: function ScreenTips, the focus cell and what is read with a cell. */
	cells?: boolean;
	/** Office Theme, which General offers as well. */
	theme?: OfficeOptionControl;
}

function displaySection(
	context: OptionsContext,
	{ screenTips, cells, theme }: AccessibilityFeatures,
): OfficeOptionSection {
	const { t } = context;
	const shortcuts: OfficeOptionControl = {
		kind: 'toggle',
		key: 'screenTipShortcuts',
		label: t('Show shortcut keys in ScreenTips'),
	};
	return {
		id: 'accessibility-display',
		title: t('Application display options'),
		controls: [
			...(screenTips ? [screenTips] : [screenTipStyleControl(context), shortcuts]),
			...(cells
				? [
						{
							kind: 'toggle' as const,
							key: 'functionTips',
							label: t('Show function ScreenTips'),
							info: t('Lists the arguments while you type a formula.'),
						},
					]
				: []),
			{
				kind: 'toggle',
				key: 'reduceMotion',
				label: t('Reduce motion'),
				info: t('Turns off animations and smooth scrolling. Your device setting also applies.'),
			},
			{
				kind: 'toggle',
				key: 'strongFocus',
				label: t('Use a thicker keyboard focus outline'),
			},
			...(theme ? [theme] : []),
		],
	};
}

/** What helps a person find and hear their place in a sheet. */
const cellSections = ({ t }: OptionsContext): OfficeOptionSection[] => [
	{
		id: 'accessibility-sheet',
		title: t('Worksheet display options'),
		controls: [
			{
				kind: 'toggle',
				key: 'focusCell',
				label: t('Highlight the row and column of the active cell'),
			},
		],
	},
	{
		id: 'accessibility-reader',
		title: t('Screen reader options'),
		description: t('Choose what is read with the address and value of a cell.'),
		controls: [
			{ kind: 'toggle', key: 'readHeaders', label: t('Read the table column header') },
			{ kind: 'toggle', key: 'readFormulas', label: t('Read the formula') },
			{ kind: 'toggle', key: 'readComments', label: t('Read the comment') },
		],
	},
];

/** File > Options > Accessibility over `chrome/accessibility-preferences`. */
export function accessibilityCategory(
	context: OptionsContext,
	features: AccessibilityFeatures = {},
): OfficeOptionCategory {
	const { t } = context;
	return {
		id: 'accessibility',
		label: t('Accessibility'),
		description: optionText(context, 'Make {product} easier to work with.'),
		sections: [
			{
				id: 'accessibility-checker',
				title: t('Accessibility Checker'),
				description: t('These settings are kept on this device.'),
				controls: [
					{
						kind: 'toggle',
						key: 'checkWhileWorking',
						label: t('Keep accessibility checker running while I work'),
						info: t('The status bar shows the result. Select it to see what needs attention.'),
					},
				],
			},
			{
				id: 'accessibility-feedback',
				title: t('Feedback options'),
				controls: [
					{
						kind: 'toggle',
						key: 'soundFeedback',
						label: t('Provide feedback with sound'),
						info: t('Plays a short tone when a file is saved or something goes wrong.'),
					},
					{
						kind: 'select',
						key: 'soundScheme',
						label: t('Sound Scheme'),
						indent: true,
						enabledBy: 'soundFeedback',
						choices: [
							{ value: 'modern', label: t('Modern') },
							{ value: 'classic', label: t('Classic') },
						],
					},
				],
			},
			displaySection(context, features),
			...(features.cells ? cellSections(context) : []),
		],
	};
}
