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
		'The clipboard holds Visio shapes.': 'Die Zwischenablage enthält Visio-Shapes.',
		'The clipboard holds Visio shapes. Choose Visio shapes to paste them.':
			'Die Zwischenablage enthält Visio-Shapes. Wählen Sie „Visio-Shapes“, um sie einzufügen.',
		'The browser did not allow reading the clipboard.':
			'Der Browser hat das Lesen der Zwischenablage nicht erlaubt.',
		'The clipboard has no text to paste (or too much).':
			'Die Zwischenablage enthält keinen Text zum Einfügen (oder zu viel).',
		'The clipboard holds no PNG, JPEG or GIF picture.':
			'Die Zwischenablage enthält kein PNG-, JPEG- oder GIF-Bild.',
		'The clipboard picture is larger than the 8 MB picture limit.':
			'Das Bild in der Zwischenablage überschreitet die Grenze von 8 MB.',
		'Open a page first.': 'Öffnen Sie zuerst eine Seite.',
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
		'The clipboard holds Visio shapes.': 'El Portapapeles contiene formas de Visio.',
		'The clipboard holds Visio shapes. Choose Visio shapes to paste them.':
			'El Portapapeles contiene formas de Visio. Elija Formas de Visio para pegarlas.',
		'The browser did not allow reading the clipboard.':
			'El explorador no permitió leer el Portapapeles.',
		'The clipboard has no text to paste (or too much).':
			'El Portapapeles no tiene texto para pegar (o tiene demasiado).',
		'The clipboard holds no PNG, JPEG or GIF picture.':
			'El Portapapeles no contiene ninguna imagen PNG, JPEG o GIF.',
		'The clipboard picture is larger than the 8 MB picture limit.':
			'La imagen del Portapapeles supera el límite de 8 MB.',
		'Open a page first.': 'Abra primero una página.',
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
		'The clipboard holds Visio shapes.': 'Le Presse-papiers contient des formes Visio.',
		'The clipboard holds Visio shapes. Choose Visio shapes to paste them.':
			'Le Presse-papiers contient des formes Visio. Choisissez Formes Visio pour les coller.',
		'The browser did not allow reading the clipboard.':
			'Le navigateur n’a pas autorisé la lecture du Presse-papiers.',
		'The clipboard has no text to paste (or too much).':
			'Le Presse-papiers ne contient pas de texte à coller (ou en contient trop).',
		'The clipboard holds no PNG, JPEG or GIF picture.':
			'Le Presse-papiers ne contient pas d’image PNG, JPEG ou GIF.',
		'The clipboard picture is larger than the 8 MB picture limit.':
			'L’image du Presse-papiers dépasse la limite de 8 Mo.',
		'Open a page first.': 'Ouvrez d’abord une page.',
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
		'The clipboard holds Visio shapes.': 'クリップボードには Visio の図形があります。',
		'The clipboard holds Visio shapes. Choose Visio shapes to paste them.':
			'クリップボードには Visio の図形があります。貼り付けるには [Visio の図形] を選択してください。',
		'The browser did not allow reading the clipboard.':
			'ブラウザーがクリップボードの読み取りを許可しませんでした。',
		'The clipboard has no text to paste (or too much).':
			'クリップボードに貼り付けるテキストがないか、多すぎます。',
		'The clipboard holds no PNG, JPEG or GIF picture.':
			'クリップボードに PNG、JPEG、GIF の画像がありません。',
		'The clipboard picture is larger than the 8 MB picture limit.':
			'クリップボードの画像が 8 MB の上限を超えています。',
		'Open a page first.': '先にページを開いてください。',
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
		'The clipboard holds Visio shapes.': '클립보드에 Visio 셰이프가 있습니다.',
		'The clipboard holds Visio shapes. Choose Visio shapes to paste them.':
			'클립보드에 Visio 셰이프가 있습니다. 붙여넣으려면 Visio 셰이프를 선택하세요.',
		'The browser did not allow reading the clipboard.':
			'브라우저가 클립보드 읽기를 허용하지 않았습니다.',
		'The clipboard has no text to paste (or too much).':
			'클립보드에 붙여넣을 텍스트가 없거나 너무 많습니다.',
		'The clipboard holds no PNG, JPEG or GIF picture.':
			'클립보드에 PNG, JPEG 또는 GIF 그림이 없습니다.',
		'The clipboard picture is larger than the 8 MB picture limit.':
			'클립보드의 그림이 8MB 제한을 초과합니다.',
		'Open a page first.': '먼저 페이지를 여세요.',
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
		'The clipboard holds Visio shapes.': '剪贴板中是 Visio 形状。',
		'The clipboard holds Visio shapes. Choose Visio shapes to paste them.':
			'剪贴板中是 Visio 形状。要粘贴它们，请选择“Visio 形状”。',
		'The browser did not allow reading the clipboard.': '浏览器不允许读取剪贴板。',
		'The clipboard has no text to paste (or too much).': '剪贴板中没有可粘贴的文本（或文本过多）。',
		'The clipboard holds no PNG, JPEG or GIF picture.': '剪贴板中没有 PNG、JPEG 或 GIF 图片。',
		'The clipboard picture is larger than the 8 MB picture limit.':
			'剪贴板中的图片超过 8 MB 的限制。',
		'Open a page first.': '请先打开一个页面。',
	},
};

export const pasteSpecialText =
	(locale: VisioLocale) =>
	(text: string): string =>
		(locale === 'en' ? undefined : PASTE_SPECIAL_STRINGS[locale][text]) ?? text;
