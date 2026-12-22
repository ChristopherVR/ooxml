/**
 * What a viewer leaves out while the rest of a long deck still parses
 * (`createProgressiveDeckController`): every entry point to work that needs the whole deck, or
 * that writes a deck-wide part the finished load is about to deliver. Expressed as a
 * customisation, so the buttons, menus, shortcuts, File pages and dialogs all follow the rules a
 * host's own customisation does. The ribbon keeps its layout instead: its deck-wide groups are
 * made inert (`loader/progressive-chrome.ts`).
 *
 * @module render/customization/customization-deck-loading
 */
import type { ViewerCustomization } from './customization-types';

const union = <T>(a: readonly T[] | undefined, b: readonly T[]): T[] => [
	...new Set([...(a ?? []), ...b]),
];

/** `customization` with the whole-deck commands removed. */
export function withDeckLoading(customization: ViewerCustomization): ViewerCustomization {
	const { backstage, contextMenu, keyboard } = customization;
	return {
		...customization,
		hiddenDialogs: union(customization.hiddenDialogs, [
			'share',
			'broadcast',
			'export',
			'print',
			'slideTemplates',
			'passwordProtection',
			'signatures',
		]),
		disabledFeatures: union(customization.disabledFeatures, ['ai']),
		hiddenPanels: union(customization.hiddenPanels, ['accessibilityPane', 'comparePane']),
		backstage: {
			...backstage,
			hiddenCards: union(backstage?.hiddenCards, ['inspect', 'embedFonts', 'versionHistory']),
		},
		contextMenu: {
			...contextMenu,
			hiddenCanvasCommands: union(contextMenu?.hiddenCanvasCommands, [
				'layout',
				'reset-slide',
				'format-background',
			]),
		},
		keyboard: { ...keyboard, disabled: union(keyboard?.disabled, ['newSlide']) },
	};
}
