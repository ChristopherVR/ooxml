// The Picture Format strings of the translated locales (see ./picture.ts), loaded with them.
import { pictureFormatStrings } from 'ooxml-core/i18n';
import { pictureFormatStringsJaKo } from 'ooxml-core/i18n/japanese-korean';
import { cropStrings, lineWeights, transparencies, type PictureFormatLabel } from './picture';

type Column = 0 | 1 | 2 | 3 | 4 | 5;
type Row = readonly [fr: string, de: string, es: string, zh: string, ja: string, ko: string];

/** The rows Word and Excel share, in the six languages. */
const sharedStrings = Object.fromEntries(
	Object.entries(pictureFormatStrings).map(([key, texts]) => [
		key,
		[...texts, ...pictureFormatStringsJaKo[key as keyof typeof pictureFormatStrings]],
	]),
) as unknown as Record<keyof typeof pictureFormatStrings, Row>;

const formatStrings = {
	...sharedStrings,
	Weight: ['Épaisseur', 'Stärke', 'Grosor', '粗细', '太さ', '두께'],
	Transparency: ['Transparence', 'Transparenz', 'Transparencia', '透明度', '透明度', '투명도'],
	Grayscale: [
		'Nuances de gris',
		'Graustufen',
		'Escala de grises',
		'灰度',
		'グレースケール',
		'회색조',
	],
	'Black and White': ['Noir et blanc', 'Schwarzweiß', 'Blanco y negro', '黑白', '白黒', '흑백'],
	Sepia: ['Sépia', 'Sepia', 'Sepia', '棕褐色', 'セピア', '세피아'],
	'Remove Background': [
		'Supprimer l’arrière-plan',
		'Hintergrund entfernen',
		'Quitar fondo',
		'删除背景',
		'背景の削除',
		'배경 제거',
	],
	'Picture Look…': [
		'Aspect de l’image…',
		'Bilddarstellung…',
		'Aspecto de la imagen…',
		'图片外观…',
		'図のスタイル…',
		'그림 모양…',
	],
	'Reset Picture & Size': [
		'Rétablir l’image et la taille',
		'Bild und Größe zurücksetzen',
		'Restablecer imagen y tamaño',
		'重设图片和大小',
		'画像とサイズのリセット',
		'그림 및 크기 원래대로',
	],
	'No Effects': ['Aucun effet', 'Keine Effekte', 'Sin efectos', '无效果', '効果なし', '효과 없음'],
	'No Outline': [
		'Sans contour',
		'Keine Kontur',
		'Sin contorno',
		'无轮廓',
		'枠線なし',
		'윤곽선 없음',
	],
	'Picture Border options': [
		'Options de bordure de l’image',
		'Bildrahmenoptionen',
		'Opciones de borde de imagen',
		'图片边框选项',
		'図の枠線のオプション',
		'그림 테두리 옵션',
	],
	'Picture border weight': [
		'Épaisseur de la bordure',
		'Bildrahmenstärke',
		'Grosor del borde de imagen',
		'图片边框粗细',
		'図の枠線の太さ',
		'그림 테두리 두께',
	],
	'Picture height (inches)': [
		'Hauteur de l’image (pouces)',
		'Bildhöhe (Zoll)',
		'Alto de imagen (pulgadas)',
		'图片高度（英寸）',
		'図の高さ (インチ)',
		'그림 높이(인치)',
	],
	'Picture width (inches)': [
		'Largeur de l’image (pouces)',
		'Bildbreite (Zoll)',
		'Ancho de imagen (pulgadas)',
		'图片宽度（英寸）',
		'図の幅 (インチ)',
		'그림 너비(인치)',
	],
	'Change Picture': [
		'Changer l’image',
		'Bild ändern',
		'Cambiar imagen',
		'更改图片',
		'画像の変更',
		'그림 변경',
	],
	'Compress Pictures': [
		'Compresser les images',
		'Bilder komprimieren',
		'Comprimir imágenes',
		'压缩图片',
		'画像の圧縮',
		'그림 압축',
	],
	'From a File…': [
		'À partir d’un fichier…',
		'Aus einer Datei…',
		'Desde un archivo…',
		'来自文件…',
		'ファイルから…',
		'파일에서…',
	],
	'From Clipboard': [
		'Depuis le Presse-papiers',
		'Aus der Zwischenablage',
		'Desde el Portapapeles',
		'来自剪贴板',
		'クリップボードから',
		'클립보드에서',
	],
	'Choose a PNG, JPEG or GIF picture.': [
		'Choisissez une image PNG, JPEG ou GIF.',
		'Wählen Sie ein PNG-, JPEG- oder GIF-Bild.',
		'Elija una imagen PNG, JPEG o GIF.',
		'请选择 PNG、JPEG 或 GIF 图片。',
		'PNG、JPEG、または GIF の画像を選択してください。',
		'PNG, JPEG 또는 GIF 그림을 선택하세요.',
	],
	'The picture is too large to use.': [
		'L’image est trop volumineuse.',
		'Das Bild ist zu groß.',
		'La imagen es demasiado grande.',
		'图片太大，无法使用。',
		'画像が大きすぎるため使用できません。',
		'그림이 너무 커서 사용할 수 없습니다.',
	],
	'The clipboard has no picture.': [
		'Le Presse-papiers ne contient aucune image.',
		'Die Zwischenablage enthält kein Bild.',
		'El Portapapeles no contiene ninguna imagen.',
		'剪贴板中没有图片。',
		'クリップボードに画像がありません。',
		'클립보드에 그림이 없습니다.',
	],
	'A picture could not be pasted: copy it again.': [
		'Une image n’a pas pu être collée : copiez-la à nouveau.',
		'Ein Bild konnte nicht eingefügt werden: Kopieren Sie es erneut.',
		'No se pudo pegar una imagen: cópiela de nuevo.',
		'无法粘贴图片：请重新复制。',
		'図を貼り付けられませんでした。もう一度コピーしてください。',
		'그림을 붙여넣을 수 없습니다. 다시 복사하세요.',
	],
	'Notes, comments and pictures could not be pasted: check your network connection, then paste again.':
		[
			'Les notes, les commentaires et les images n’ont pas pu être collés : vérifiez votre connexion réseau, puis collez à nouveau.',
			'Notizen, Kommentare und Bilder konnten nicht eingefügt werden: Überprüfen Sie Ihre Netzwerkverbindung, und fügen Sie erneut ein.',
			'No se pudieron pegar las notas, los comentarios ni las imágenes: compruebe la conexión de red y vuelva a pegar.',
			'无法粘贴注释、批注和图片：请检查网络连接，然后重新粘贴。',
			'注、コメント、図を貼り付けられませんでした。ネットワーク接続を確認してから、もう一度貼り付けてください。',
			'각주, 메모 및 그림을 붙여넣을 수 없습니다. 네트워크 연결을 확인한 다음 다시 붙여넣으세요.',
		],
	'A drawing could not be pasted: this editor cannot make a complete copy of it.': [
		'Un dessin n’a pas pu être collé : cet éditeur ne peut pas en faire une copie complète.',
		'Eine Zeichnung konnte nicht eingefügt werden: Dieser Editor kann sie nicht vollständig kopieren.',
		'No se pudo pegar un dibujo: este editor no puede hacer una copia completa de él.',
		'无法粘贴绘图：此编辑器无法为其创建完整副本。',
		'図形を貼り付けられませんでした。このエディターでは完全なコピーを作成できません。',
		'그리기 개체를 붙여넣을 수 없습니다. 이 편집기에서는 완전한 복사본을 만들 수 없습니다.',
	],
	Brightness: ['Luminosité', 'Helligkeit', 'Brillo', '亮度', '明るさ', '밝기'],
	Contrast: ['Contraste', 'Kontrast', 'Contraste', '对比度', 'コントラスト', '대비'],
} as const satisfies Record<PictureFormatLabel, Row>;
function labels(column: Column) {
	const decimal = column < 3 ? ',' : '.';
	const percent = decimal === ',' ? ' %' : '%';
	return Object.fromEntries([
		...Object.entries(formatStrings).map(([key, values]) => [key, values[column]]),
		...transparencies.map((n) => [`${n}%`, `${n}${percent}`]),
		...lineWeights.map((n) => [
			`${n} pt`,
			`${String(n).replace('.', decimal)} ${column === 3 ? '磅' : 'pt'}`,
		]),
	]) as Record<PictureFormatLabel, string>;
}

const fromValues = (column: Column, values: string[]) => ({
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

export const jaPicture = fromValues(4, [
	'図の形式',
	'トリミング (%)',
	'トリミング位置 (インチ)',
	'図形に合わせてトリミング',
	'縦横比',
	'トリミング後も図の一部が表示される必要があります。',
	'以前の形式の VML 図はトリミングできません。',
	'以前の形式の VML 図では、この編集は使用できません。',
]);

export const koPicture = fromValues(5, [
	'그림 서식',
	'자르기(%)',
	'자를 위치(인치)',
	'도형에 맞춰 자르기',
	'가로 세로 비율',
	'자른 후에도 그림의 일부가 표시되어야 합니다.',
	'레거시 VML 그림은 자를 수 없습니다.',
	'레거시 VML 그림에서는 이 편집을 사용할 수 없습니다.',
]);
