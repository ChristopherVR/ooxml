/**
 * Insert > SmartArt, the SmartArt Design tab, the Insert SmartArt dialog and the SmartArt text
 * pane: the shared SmartArt UI strings (`DIAGRAM_UI_STRINGS` of `ooxml-core/diagram`, which Excel
 * shows too) plus Word's own notice. English only: the translations are in
 * ./smartart-translations.ts, which loads with the other strings of a language.
 */
import { DIAGRAM_UI_STRINGS_EN } from 'ooxml-core/diagram/ui';

export const enSmartArt = {
	...DIAGRAM_UI_STRINGS_EN,
	'Drawn with an approximate layout computed here; not Word-identical.':
		'Drawn with an approximate layout computed here; not Word-identical.',
} as const;

export type SmartArtStrings = Record<keyof typeof enSmartArt, string>;
