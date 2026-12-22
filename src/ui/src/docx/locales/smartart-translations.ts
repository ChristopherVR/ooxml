// The SmartArt strings of the translated locales (see ./smartart.ts): the shared SmartArt UI
// strings of `ooxml-core/diagram` plus Word's own notice.
import { DIAGRAM_UI_STRINGS } from 'ooxml-core/diagram/ui';
import { DIAGRAM_UI_STRINGS_JA, DIAGRAM_UI_STRINGS_KO } from 'ooxml-core/i18n/japanese-korean';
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

export const jaSmartArt: SmartArtStrings = {
	...DIAGRAM_UI_STRINGS_JA,
	'Drawn with an approximate layout computed here; not Word-identical.':
		'ここで計算した近似レイアウトで描画されています。Word と同一ではありません。',
};

export const koSmartArt: SmartArtStrings = {
	...DIAGRAM_UI_STRINGS_KO,
	'Drawn with an approximate layout computed here; not Word-identical.':
		'여기서 계산한 근사 레이아웃으로 그려졌으며 Word와 동일하지는 않습니다.',
};
