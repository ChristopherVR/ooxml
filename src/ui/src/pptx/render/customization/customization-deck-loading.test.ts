import { expect, it } from 'vitest';

import { createCustomizationController } from './customization-controller';
import { isDialogAvailable, isFeatureEnabled } from './customization-resolve';

it('leaves out whole-deck commands while the deck loads, and nothing the host asked for', () => {
	const controller = createCustomizationController({ hiddenDialogs: ['equation'] });
	controller.setDeckLoading(true);
	const loading = controller.getResolved();
	expect(isDialogAvailable(loading, 'share')).toBe(false);
	expect(isDialogAvailable(loading, 'export')).toBe(false);
	expect(isDialogAvailable(loading, 'equation')).toBe(false);
	expect(isFeatureEnabled(loading, 'ai')).toBe(false);
	expect(loading.keyboard.disabled.has('newSlide')).toBe(true);
	expect(loading.hiddenBackstagePages.has('save')).toBe(false);
	expect(controller.api.getCustomization()).toEqual({ hiddenDialogs: ['equation'] });

	controller.setDeckLoading(false);
	const loaded = controller.getResolved();
	expect(isDialogAvailable(loaded, 'share')).toBe(true);
	expect(isDialogAvailable(loaded, 'equation')).toBe(false);
});
