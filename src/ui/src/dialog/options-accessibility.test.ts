import { describe, expect, it } from 'vitest';
import { optionStrings } from 'ooxml-core/i18n';
import { jaOptionStrings, koOptionStrings } from 'ooxml-core/i18n/japanese-korean';
import { ACCESSIBILITY_DEFAULTS } from '../chrome/accessibility-preferences';
import { accessibilityCategory } from './options-accessibility';
import { userInterfaceSection } from './options-categories';

const plain = { product: 'Excel', t: (text: string) => text };
const controls = (category: ReturnType<typeof accessibilityCategory>) =>
	category.sections.flatMap((section) => section.controls);

describe('the Accessibility page', () => {
	it('offers a control for every setting Excel keeps, and none that does nothing', () => {
		const page = accessibilityCategory(plain, { cells: true });
		expect(page.disabled).toBeUndefined();
		expect(page.description).toBe('Make Excel easier to work with.');
		const keys = controls(page).map(({ key }) => key);
		expect(keys.sort()).toEqual(Object.keys(ACCESSIBILITY_DEFAULTS).sort());
		expect(controls(page).some(({ disabled }) => disabled)).toBe(false);
	});

	it('leaves the cell settings to Excel and takes the ScreenTip control of a product', () => {
		const keys = (page: ReturnType<typeof accessibilityCategory>) =>
			controls(page).map(({ key }) => key);
		const word = keys(accessibilityCategory({ ...plain, product: 'Word' }));
		expect(word).toContain('screenTipStyle');
		for (const key of ['focusCell', 'functionTips', 'readFormulas'])
			expect(word).not.toContain(key);
		const visio = keys(
			accessibilityCategory(plain, {
				screenTips: { kind: 'toggle', key: 'screenTips', label: 'ScreenTips' },
			}),
		);
		expect(visio).toContain('screenTips');
		expect(visio).not.toContain('screenTipStyle');
	});

	it('shares the ScreenTip style with General', () => {
		const general = userInterfaceSection(plain).controls.find(
			({ key }) => key === 'screenTipStyle',
		);
		expect(controls(accessibilityCategory(plain))).toContainEqual(general);
	});

	it('is translated in every language', () => {
		const used = new Set<string>();
		const t = (text: string) => {
			used.add(text);
			return text;
		};
		accessibilityCategory({ product: 'Excel', t }, { cells: true });
		const dictionaries = {
			...optionStrings,
			ja: jaOptionStrings,
			ko: koOptionStrings,
		};
		for (const [locale, strings] of Object.entries(dictionaries))
			expect({ locale, missing: [...used].filter((text) => !strings[text]) }).toEqual({
				locale,
				missing: [],
			});
	});
});
