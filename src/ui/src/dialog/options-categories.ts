import type {
	OfficeOptionCategory,
	OfficeOptionControl,
	OfficeOptionSection,
	OfficeOptionsLabels,
} from './options-dialog';

/**
 * The File > Options categories every product shares, as builders over the product's translate
 * function (English keys, see `optionStrings` in `ooxml-core/i18n`). A product supplies the
 * settings it really honours and takes the rest from here: the Office category order, and the
 * honest "not available yet" panes for what it cannot do, so Word, Excel and Visio read like
 * PowerPoint's Options. Nothing here pretends to work.
 */
export interface OptionsContext {
	/** Product name for the `{product}` placeholders: "Word", "Excel", "Visio". */
	product: string;
	/** Display-language lookup; identity for English-only products. */
	t(text: string): string;
}

export type UnavailableKind = 'proofing' | 'language' | 'advanced' | 'ribbon';

interface UnavailableText {
	id: string;
	label: string;
	description: string;
	reason: string;
}

const UNAVAILABLE: Record<UnavailableKind, UnavailableText> = {
	proofing: {
		id: 'proofing',
		label: 'Proofing',
		description: 'Change how {product} corrects and formats your text.',
		reason: 'Not available yet. Needs rich text formatting.',
	},
	language: {
		id: 'language',
		label: 'Language',
		description: 'Set the Office Language Preferences.',
		reason: 'Not available yet. The display language is fixed.',
	},
	advanced: {
		id: 'advanced',
		label: 'Advanced',
		description: 'Advanced options for working with {product}.',
		reason: 'Not available yet. The editing behaviour is fixed.',
	},
	ribbon: {
		id: 'ribbon',
		label: 'Customize Ribbon',
		description: 'Customize the Ribbon and keyboard shortcuts.',
		reason: 'Not available yet. The ribbon layout is fixed.',
	},
};

/** A pane's English text with `{product}` filled in, translated first. */
export function optionText(context: OptionsContext, text: string): string {
	return context.t(text).replace('{product}', context.product);
}

/**
 * A category the product cannot offer yet: it keeps its place in the list and says why. `text`
 * replaces the shared wording where a product has something more specific to say (its text goes
 * through `t` like the rest).
 */
export function unavailableCategory(
	context: OptionsContext,
	kind: UnavailableKind,
	text: Partial<Pick<UnavailableText, 'description' | 'reason'>> = {},
): OfficeOptionCategory {
	const entry = UNAVAILABLE[kind];
	return {
		id: entry.id,
		label: context.t(entry.label),
		description: optionText(context, text.description ?? entry.description),
		sections: [],
		disabled: optionText(context, text.reason ?? entry.reason),
	};
}

/** A disabled row for something Office offers that this product does not do yet. */
export function unavailableControl(
	context: OptionsContext,
	control: OfficeOptionControl,
	reason: string,
): OfficeOptionControl {
	return { ...control, disabled: context.t(reason) };
}

/** Office's ScreenTip style; General and Accessibility offer the same setting. */
export const screenTipStyleControl = ({ t }: OptionsContext): OfficeOptionControl => ({
	kind: 'select',
	key: 'screenTipStyle',
	label: t('ScreenTip style'),
	info: t('Commands that are not available always say why.'),
	choices: [
		{ value: 'descriptions', label: t('Show feature descriptions in ScreenTips') },
		{ value: 'plain', label: t("Don't show feature descriptions in ScreenTips") },
		{ value: 'off', label: t("Don't show ScreenTips") },
	],
});

/**
 * "User Interface options": Office's three display settings. The Mini Toolbar is not drawn yet, nor
 * is live preview, except in a product that has it and gives its label.
 */
export function userInterfaceSection(
	context: OptionsContext,
	has: { livePreview?: string | undefined } = {},
): OfficeOptionSection {
	const { t } = context;
	return {
		id: 'ui',
		title: t('User Interface options'),
		controls: [
			{
				kind: 'toggle',
				key: 'miniToolbar',
				label: t('Show Mini Toolbar on selection'),
				disabled: t('Not available yet. Needs rich text formatting.'),
			},
			{
				kind: 'toggle',
				key: 'livePreview',
				label: has.livePreview ?? t('Enable Live Preview'),
				...(!has.livePreview && {
					disabled: t(
						'Not available yet. Styles are applied on click; hover previews are not drawn yet.',
					),
				}),
			},
			screenTipStyleControl(context),
		],
	};
}

/** "Personalize your copy of Microsoft Office": the product's own name, theme and the like. */
export function personalizeSection(
	context: OptionsContext,
	controls: readonly OfficeOptionControl[],
	description?: string,
): OfficeOptionSection {
	return {
		id: 'personalize',
		title: context.t('Personalize your copy of Microsoft Office'),
		...(description ? { description } : {}),
		controls,
	};
}

/** The dialog's own buttons in the product's language. */
export function optionsLabels(context: OptionsContext): OfficeOptionsLabels {
	const { t } = context;
	return {
		ok: t('OK'),
		cancel: t('Cancel'),
		reset: t('Reset all options'),
		categories: t('Categories'),
		close: t('Close'),
	};
}
