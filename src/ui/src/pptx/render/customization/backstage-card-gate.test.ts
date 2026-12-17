import { describe, expect, it } from 'vitest';

import { backstageCardsFor } from '../backstage-cards';
import { EMPTY_RESOLVED_CUSTOMIZATION, resolveCustomization } from './customization-resolve';
import { customizeBackstageCards, isBackstageCardAvailable } from './customization-surfaces';

const infoCards = (...args: Parameters<typeof customizeBackstageCards>): string[] =>
	customizeBackstageCards(...args).map((card) => card.id);

describe('customizeBackstageCards gate', () => {
	it('keeps every Info card on an editable deck', () => {
		expect(infoCards(backstageCardsFor('info'), EMPTY_RESOLVED_CUSTOMIZATION)).toEqual([
			'protect',
			'inspect',
			'embedFonts',
			'signatures',
			'versionHistory',
		]);
	});

	it('drops the commands that change the file on a read-only deck', () => {
		const expected = ['inspect', 'signatures'];
		expect(
			infoCards(backstageCardsFor('info'), EMPTY_RESOLVED_CUSTOMIZATION, { canEdit: false }),
		).toEqual(expected);
		const hostReadOnly = resolveCustomization({ capabilities: { edit: false } });
		expect(infoCards(backstageCardsFor('info'), hostReadOnly)).toEqual(expected);
		expect(infoCards(backstageCardsFor('info'), hostReadOnly, { canEdit: true })).toEqual(expected);
	});

	it('keeps the Save As and Export cards on a read-only deck', () => {
		const gate = { canEdit: false, hasMacros: true };
		expect(infoCards(backstageCardsFor('saveAs'), EMPTY_RESOLVED_CUSTOMIZATION, gate)).toEqual([
			'saveAsPptx',
			'saveAsPpsx',
			'saveAsPptm',
			'saveAsPpt',
		]);
		expect(infoCards(backstageCardsFor('export'), EMPTY_RESOLVED_CUSTOMIZATION, gate)).toContain(
			'pdf',
		);
	});

	it('drops Save as .pptm only when the deck is known to have no macros', () => {
		const saveAs = backstageCardsFor('saveAs');
		expect(infoCards(saveAs, EMPTY_RESOLVED_CUSTOMIZATION)).toContain('saveAsPptm');
		expect(infoCards(saveAs, EMPTY_RESOLVED_CUSTOMIZATION, { hasMacros: false })).not.toContain(
			'saveAsPptm',
		);
	});

	it('still honours the host hidden cards', () => {
		const resolved = resolveCustomization({ hiddenDialogs: ['passwordProtection'] });
		expect(isBackstageCardAvailable(resolved, 'protect', { canEdit: true })).toBe(false);
		expect(isBackstageCardAvailable(resolved, 'embedFonts', { canEdit: true })).toBe(true);
	});
});
