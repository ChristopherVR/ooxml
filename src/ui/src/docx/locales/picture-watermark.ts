import { enPictureWatermark } from './en-picture-watermark';

type Keys = keyof typeof enPictureWatermark;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enPictureWatermark).map((key, index) => [key, values[index]!]),
	) as Record<Keys, string>;
export const frPictureWatermark = fromValues([
	'Filigrane image',
	'Sélectionner l’image…',
	'Échelle',
	'Automatique',
	'Estompé',
	'Sélectionnez une image pour le filigrane.',
]);
export const dePictureWatermark = fromValues([
	'Bildwasserzeichen',
	'Bild auswählen…',
	'Skalieren',
	'Automatisch',
	'Auswaschen',
	'Wählen Sie ein Bild für das Wasserzeichen aus.',
]);
export const esPictureWatermark = fromValues([
	'Marca de agua de imagen',
	'Seleccionar imagen…',
	'Escala',
	'Automática',
	'Decolorar',
	'Seleccione una imagen para la marca de agua.',
]);
export const zhPictureWatermark = fromValues([
	'图片水印',
	'选择图片…',
	'缩放',
	'自动',
	'冲蚀',
	'请选择水印图片。',
]);

export const jaPictureWatermark = fromValues([
	'図の透かし',
	'図の選択…',
	'倍率',
	'自動',
	'ウォッシュアウト',
	'透かしに使用する図を選択してください。',
]);

export const koPictureWatermark = fromValues([
	'그림 워터마크',
	'그림 선택…',
	'배율',
	'자동',
	'희미하게',
	'워터마크에 사용할 그림을 선택하세요.',
]);
