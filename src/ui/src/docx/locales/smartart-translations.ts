// The SmartArt strings of the translated locales (see ./smartart.ts): the shared SmartArt UI
// strings of `ooxml-core/diagram` plus Word's own notice.
import { DIAGRAM_UI_STRINGS } from 'ooxml-core/diagram/ui';
import type { SmartArtStrings } from './smartart';

export const frSmartArt: SmartArtStrings = {
	...DIAGRAM_UI_STRINGS.fr,
	'Drawn with an approximate layout computed here; not Word-identical.':
		'Dessiné avec une disposition approximative calculée ici ; différent de Word.',
};

export const deSmartArt: SmartArtStrings = {
	...DIAGRAM_UI_STRINGS.de,
	'Drawn with an approximate layout computed here; not Word-identical.':
		'Mit einem hier berechneten Näherungslayout gezeichnet; nicht identisch mit Word.',
};

export const esSmartArt: SmartArtStrings = {
	...DIAGRAM_UI_STRINGS.es,
	'Drawn with an approximate layout computed here; not Word-identical.':
		'Dibujado con un diseño aproximado calculado aquí; no es idéntico a Word.',
};

export const zhSmartArt: SmartArtStrings = {
	...DIAGRAM_UI_STRINGS['zh-CN'],
	'Drawn with an approximate layout computed here; not Word-identical.':
		'使用此处计算的近似版式绘制；与 Word 不完全相同。',
};
