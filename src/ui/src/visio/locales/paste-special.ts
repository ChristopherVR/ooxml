import type { VisioLocale } from '../ribbon-locale';

/**
 * Wording of the Paste Special dialog, keyed by the English text; it loads with the dialog. Not
 * reviewed by native speakers.
 */
export const PASTE_SPECIAL_STRINGS: Readonly<
	Record<Exclude<VisioLocale, 'en'>, Readonly<Record<string, string>>>
> = {
	de: {
		'Paste Special': 'Inhalte einfügen',
		As: 'Als',
		'Visio shapes': 'Visio-Shapes',
		'Formatted text': 'Formatierter Text',
		'Unformatted text': 'Unformatierter Text',
		'Picture (PNG, JPEG or GIF)': 'Bild (PNG, JPEG oder GIF)',
		OK: 'OK',
		Cancel: 'Abbrechen',
		'This browser cannot read pictures from the clipboard.':
			'Dieser Browser kann keine Bilder aus der Zwischenablage lesen.',
	},
	es: {
		'Paste Special': 'Pegado especial',
		As: 'Como',
		'Visio shapes': 'Formas de Visio',
		'Formatted text': 'Texto con formato',
		'Unformatted text': 'Texto sin formato',
		'Picture (PNG, JPEG or GIF)': 'Imagen (PNG, JPEG o GIF)',
		OK: 'Aceptar',
		Cancel: 'Cancelar',
		'This browser cannot read pictures from the clipboard.':
			'Este explorador no puede leer imágenes del Portapapeles.',
	},
	fr: {
		'Paste Special': 'Collage spécial',
		As: 'En tant que',
		'Visio shapes': 'Formes Visio',
		'Formatted text': 'Texte mis en forme',
		'Unformatted text': 'Texte non mis en forme',
		'Picture (PNG, JPEG or GIF)': 'Image (PNG, JPEG ou GIF)',
		OK: 'OK',
		Cancel: 'Annuler',
		'This browser cannot read pictures from the clipboard.':
			'Ce navigateur ne peut pas lire les images du Presse-papiers.',
	},
	ja: {
		'Paste Special': '形式を選択して貼り付け',
		As: '貼り付ける形式',
		'Visio shapes': 'Visio の図形',
		'Formatted text': '書式付きテキスト',
		'Unformatted text': '書式なしテキスト',
		'Picture (PNG, JPEG or GIF)': '画像 (PNG、JPEG、GIF)',
		OK: 'OK',
		Cancel: 'キャンセル',
		'This browser cannot read pictures from the clipboard.':
			'このブラウザーはクリップボードの画像を読み取れません。',
	},
	ko: {
		'Paste Special': '선택하여 붙여넣기',
		As: '형식',
		'Visio shapes': 'Visio 셰이프',
		'Formatted text': '서식 있는 텍스트',
		'Unformatted text': '서식 없는 텍스트',
		'Picture (PNG, JPEG or GIF)': '그림(PNG, JPEG 또는 GIF)',
		OK: '확인',
		Cancel: '취소',
		'This browser cannot read pictures from the clipboard.':
			'이 브라우저는 클립보드의 그림을 읽을 수 없습니다.',
	},
	'zh-CN': {
		'Paste Special': '选择性粘贴',
		As: '形式',
		'Visio shapes': 'Visio 形状',
		'Formatted text': '带格式文本',
		'Unformatted text': '无格式文本',
		'Picture (PNG, JPEG or GIF)': '图片（PNG、JPEG 或 GIF）',
		OK: '确定',
		Cancel: '取消',
		'This browser cannot read pictures from the clipboard.': '此浏览器无法读取剪贴板中的图片。',
	},
};

export const pasteSpecialText =
	(locale: VisioLocale) =>
	(text: string): string =>
		(locale === 'en' ? undefined : PASTE_SPECIAL_STRINGS[locale][text]) ?? text;
