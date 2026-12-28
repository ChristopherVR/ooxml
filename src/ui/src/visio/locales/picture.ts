import { interpolate } from 'ooxml-core/i18n';
import type { VisioLocale } from '../ribbon-locale';

export type PictureTranslate = (text: string, values?: Record<string, string>) => string;

/**
 * Wording of the Format Picture dialog, keyed by the English text; it loads with the dialog. Not
 * reviewed by native speakers.
 */
export const PICTURE_STRINGS: Readonly<
	Record<Exclude<VisioLocale, 'en'>, Readonly<Record<string, string>>>
> = {
	de: {
		'Format Picture': 'Bild formatieren',
		'Brightness (%)': 'Helligkeit (%)',
		'Contrast (%)': 'Kontrast (%)',
		Gamma: 'Gamma',
		'Transparency (%)': 'Transparenz (%)',
		'Blur (%)': 'Weichzeichnen (%)',
		'Sharpen (%)': 'Schärfen (%)',
		'Denoise (%)': 'Rauschen entfernen (%)',
		OK: 'OK',
		Reset: 'Zurücksetzen',
		Cancel: 'Abbrechen',
		'{field}: enter a number from {min} to {max}.':
			'{field}: Geben Sie eine Zahl von {min} bis {max} ein.',
	},
	es: {
		'Format Picture': 'Formato de imagen',
		'Brightness (%)': 'Brillo (%)',
		'Contrast (%)': 'Contraste (%)',
		Gamma: 'Gamma',
		'Transparency (%)': 'Transparencia (%)',
		'Blur (%)': 'Desenfoque (%)',
		'Sharpen (%)': 'Nitidez (%)',
		'Denoise (%)': 'Reducción de ruido (%)',
		OK: 'Aceptar',
		Reset: 'Restablecer',
		Cancel: 'Cancelar',
		'{field}: enter a number from {min} to {max}.': '{field}: escriba un número de {min} a {max}.',
	},
	fr: {
		'Format Picture': 'Format de l’image',
		'Brightness (%)': 'Luminosité (%)',
		'Contrast (%)': 'Contraste (%)',
		Gamma: 'Gamma',
		'Transparency (%)': 'Transparence (%)',
		'Blur (%)': 'Flou (%)',
		'Sharpen (%)': 'Netteté (%)',
		'Denoise (%)': 'Réduction du bruit (%)',
		OK: 'OK',
		Reset: 'Réinitialiser',
		Cancel: 'Annuler',
		'{field}: enter a number from {min} to {max}.': '{field} : entrez un nombre de {min} à {max}.',
	},
	ja: {
		'Format Picture': '図の書式設定',
		'Brightness (%)': '明るさ (%)',
		'Contrast (%)': 'コントラスト (%)',
		Gamma: 'ガンマ',
		'Transparency (%)': '透明度 (%)',
		'Blur (%)': 'ぼかし (%)',
		'Sharpen (%)': 'シャープ (%)',
		'Denoise (%)': 'ノイズ除去 (%)',
		OK: 'OK',
		Reset: 'リセット',
		Cancel: 'キャンセル',
		'{field}: enter a number from {min} to {max}.':
			'{field}: {min} から {max} までの数値を入力してください。',
	},
	ko: {
		'Format Picture': '그림 서식',
		'Brightness (%)': '밝기 (%)',
		'Contrast (%)': '대비 (%)',
		Gamma: '감마',
		'Transparency (%)': '투명도 (%)',
		'Blur (%)': '흐리게 (%)',
		'Sharpen (%)': '선명하게 (%)',
		'Denoise (%)': '노이즈 제거 (%)',
		OK: '확인',
		Reset: '다시 설정',
		Cancel: '취소',
		'{field}: enter a number from {min} to {max}.':
			'{field}: {min}에서 {max} 사이의 숫자를 입력하세요.',
	},
	'zh-CN': {
		'Format Picture': '设置图片格式',
		'Brightness (%)': '亮度 (%)',
		'Contrast (%)': '对比度 (%)',
		Gamma: '灰度系数',
		'Transparency (%)': '透明度 (%)',
		'Blur (%)': '模糊 (%)',
		'Sharpen (%)': '锐化 (%)',
		'Denoise (%)': '降噪 (%)',
		OK: '确定',
		Reset: '重置',
		Cancel: '取消',
		'{field}: enter a number from {min} to {max}.': '{field}: 请输入 {min} 到 {max} 之间的数字。',
	},
};

export const pictureText =
	(locale: VisioLocale): PictureTranslate =>
	(text, values = {}) =>
		interpolate((locale === 'en' ? undefined : PICTURE_STRINGS[locale][text]) ?? text, values);
