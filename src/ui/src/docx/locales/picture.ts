import { pictureFormatStrings } from 'ooxml-core/i18n';
export const transparencies = [0, 15, 30, 50, 65, 80, 95];
export const lineWeights = [0.25, 0.5, 0.75, 1, 1.5, 2.25, 3, 4.5, 6];

const formatStrings = {
	...pictureFormatStrings,
	Weight: ['Épaisseur', 'Stärke', 'Grosor', '粗细'],
	Transparency: ['Transparence', 'Transparenz', 'Transparencia', '透明度'],
	Grayscale: ['Nuances de gris', 'Graustufen', 'Escala de grises', '灰度'],
	'Black and White': ['Noir et blanc', 'Schwarzweiß', 'Blanco y negro', '黑白'],
	Sepia: ['Sépia', 'Sepia', 'Sepia', '棕褐色'],
	'Remove Background': [
		'Supprimer l’arrière-plan',
		'Hintergrund entfernen',
		'Quitar fondo',
		'删除背景',
	],
	'Picture Look…': ['Aspect de l’image…', 'Bilddarstellung…', 'Aspecto de la imagen…', '图片外观…'],
	'Reset Picture & Size': [
		'Rétablir l’image et la taille',
		'Bild und Größe zurücksetzen',
		'Restablecer imagen y tamaño',
		'重设图片和大小',
	],
	'No Effects': ['Aucun effet', 'Keine Effekte', 'Sin efectos', '无效果'],
	'No Outline': ['Sans contour', 'Keine Kontur', 'Sin contorno', '无轮廓'],
	'Picture Border options': [
		'Options de bordure de l’image',
		'Bildrahmenoptionen',
		'Opciones de borde de imagen',
		'图片边框选项',
	],
	'Picture border weight': [
		'Épaisseur de la bordure',
		'Bildrahmenstärke',
		'Grosor del borde de imagen',
		'图片边框粗细',
	],
	'Picture height (inches)': [
		'Hauteur de l’image (pouces)',
		'Bildhöhe (Zoll)',
		'Alto de imagen (pulgadas)',
		'图片高度（英寸）',
	],
	'Picture width (inches)': [
		'Largeur de l’image (pouces)',
		'Bildbreite (Zoll)',
		'Ancho de imagen (pulgadas)',
		'图片宽度（英寸）',
	],
	'Change Picture': ['Changer l’image', 'Bild ändern', 'Cambiar imagen', '更改图片'],
	'Compress Pictures': [
		'Compresser les images',
		'Bilder komprimieren',
		'Comprimir imágenes',
		'压缩图片',
	],
	'From a File…': ['À partir d’un fichier…', 'Aus einer Datei…', 'Desde un archivo…', '来自文件…'],
	'From Clipboard': [
		'Depuis le Presse-papiers',
		'Aus der Zwischenablage',
		'Desde el Portapapeles',
		'来自剪贴板',
	],
	'Choose a PNG, JPEG or GIF picture.': [
		'Choisissez une image PNG, JPEG ou GIF.',
		'Wählen Sie ein PNG-, JPEG- oder GIF-Bild.',
		'Elija una imagen PNG, JPEG o GIF.',
		'请选择 PNG、JPEG 或 GIF 图片。',
	],
	'The picture is too large to use.': [
		'L’image est trop volumineuse.',
		'Das Bild ist zu groß.',
		'La imagen es demasiado grande.',
		'图片太大，无法使用。',
	],
	'The clipboard has no picture.': [
		'Le Presse-papiers ne contient aucune image.',
		'Die Zwischenablage enthält kein Bild.',
		'El Portapapeles no contiene ninguna imagen.',
		'剪贴板中没有图片。',
	],
	'A picture could not be pasted: copy it again.': [
		'Une image n’a pas pu être collée : copiez-la à nouveau.',
		'Ein Bild konnte nicht eingefügt werden: Kopieren Sie es erneut.',
		'No se pudo pegar una imagen: cópiela de nuevo.',
		'无法粘贴图片：请重新复制。',
	],
	Brightness: ['Luminosité', 'Helligkeit', 'Brillo', '亮度'],
	Contrast: ['Contraste', 'Kontrast', 'Contraste', '对比度'],
} as const;
function labels(column?: 0 | 1 | 2 | 3) {
	const decimal = column !== undefined && column !== 3 ? ',' : '.';
	const percent = decimal === ',' ? ' %' : '%';
	return Object.fromEntries([
		...Object.entries(formatStrings).map(([key, values]) => [
			key,
			column === undefined ? key : values[column],
		]),
		...transparencies.map((n) => [`${n}%`, `${n}${percent}`]),
		...lineWeights.map((n) => [
			`${n} pt`,
			`${String(n).replace('.', decimal)} ${column === 3 ? '磅' : 'pt'}`,
		]),
	]) as Record<keyof typeof formatStrings, string>;
}

/** The Picture Format tab, its Crop commands and the Format Picture crop fields. Keys are the English UI text. */
const cropStrings = {
	'tab.picture-format': 'Picture Format',
	'Crop (%)': 'Crop (%)',
	'Crop from (in)': 'Crop from (in)',
	'Crop to Shape': 'Crop to Shape',
	'Aspect Ratio': 'Aspect Ratio',
	'The crop must leave part of the picture showing.':
		'The crop must leave part of the picture showing.',
	'Cropping is unavailable for legacy VML pictures.':
		'Cropping is unavailable for legacy VML pictures.',
	'This edit is unavailable for legacy VML pictures.':
		'This edit is unavailable for legacy VML pictures.',
} as const;
export const enPicture = { ...labels(), ...cropStrings };
/** Crop > Aspect Ratio's choices read the same in every language. */
export const aspectRatioLabels = {
	'1:1': '1:1',
	'2:3': '2:3',
	'3:4': '3:4',
	'3:5': '3:5',
	'4:5': '4:5',
	'3:2': '3:2',
	'4:3': '4:3',
	'5:3': '5:3',
	'5:4': '5:4',
	'16:9': '16:9',
	'16:10': '16:10',
} as const;
const fromValues = (column: 0 | 1 | 2 | 3, values: string[]) => ({
	...labels(column),
	...(Object.fromEntries(
		Object.keys(cropStrings).map((key, index) => [key, values[index]!]),
	) as Record<keyof typeof cropStrings, string>),
});
export const frPicture = fromValues(0, [
	"Format de l'image",
	'Rognage (%)',
	'Rogner à partir de (po)',
	'Rogner à la forme',
	'Rapport hauteur/largeur',
	"Le rognage doit laisser une partie de l'image visible.",
	'Le rognage n’est pas disponible pour les anciennes images VML.',
	'Cette modification n’est pas disponible pour les anciennes images VML.',
]);
export const dePicture = fromValues(1, [
	'Bildformat',
	'Zuschneiden (%)',
	'Zuschneiden ab (Zoll)',
	'Auf Form zuschneiden',
	'Seitenverhältnis',
	'Beim Zuschneiden muss ein Teil des Bilds sichtbar bleiben.',
	'Ältere VML-Bilder können nicht zugeschnitten werden.',
	'Diese Bearbeitung ist für ältere VML-Bilder nicht verfügbar.',
]);
export const esPicture = fromValues(2, [
	'Formato de imagen',
	'Recorte (%)',
	'Recortar desde (pulg.)',
	'Recortar a la forma',
	'Relación de aspecto',
	'El recorte debe dejar visible parte de la imagen.',
	'El recorte no está disponible para imágenes VML antiguas.',
	'Esta edición no está disponible para imágenes VML antiguas.',
]);
export const zhPicture = fromValues(3, [
	'图片格式',
	'裁剪 (%)',
	'裁剪自 (英寸)',
	'裁剪为形状',
	'纵横比',
	'裁剪后必须保留部分图片可见。',
	'旧版 VML 图片不支持裁剪。',
	'旧版 VML 图片不支持此编辑操作。',
]);
