import { normalizeLocale } from 'ooxml-core/i18n';

const LOCALES = ['en', 'fr', 'de', 'es', 'zh-CN'] as const;

/** Labels of the WordArt gradient editor and adjustment handles, loaded with them. */
const STRINGS = {
	gradient: [
		'Gradient fill',
		'Remplissage dégradé',
		'Farbverlaufsfüllung',
		'Relleno degradado',
		'渐变填充',
	],
	stops: [
		'Gradient stops',
		'Points de dégradé',
		'Farbverlaufstopps',
		'Puntos de degradado',
		'渐变光圈',
	],
	stop: [
		'Stop {n}, {p}%',
		'Point {n}, {p} %',
		'Stopp {n}, {p} %',
		'Punto {n}, {p} %',
		'光圈 {n}，{p}%',
	],
	add: ['Add stop', 'Ajouter un point', 'Stopp hinzufügen', 'Agregar punto', '添加光圈'],
	remove: ['Remove stop', 'Supprimer le point', 'Stopp entfernen', 'Quitar punto', '删除光圈'],
	position: ['Position (%)', 'Position (%)', 'Position (%)', 'Posición (%)', '位置 (%)'],
	angle: ['Angle (°)', 'Angle (°)', 'Winkel (°)', 'Ángulo (°)', '角度 (°)'],
	color: ['Stop color', 'Couleur du point', 'Farbe des Stopps', 'Color del punto', '光圈颜色'],
	fill: ['Fill color', 'Couleur de remplissage', 'Füllfarbe', 'Color de relleno', '填充颜色'],
	theme: ['Theme Colors', 'Couleurs du thème', 'Designfarben', 'Colores del tema', '主题颜色'],
	standard: [
		'Standard Colors',
		'Couleurs standard',
		'Standardfarben',
		'Colores estándar',
		'标准色',
	],
	more: ['More Colors…', 'Autres couleurs…', 'Weitere Farben…', 'Más colores…', '其他颜色…'],
	adjust: ['Adjustment {n}', 'Ajustement {n}', 'Anpassung {n}', 'Ajuste {n}', '调整 {n}'],
	lighter: [
		'{c}, Lighter {p}%',
		'{c}, plus clair {p} %',
		'{c}, heller {p} %',
		'{c}, claro {p} %',
		'{c}，淡色 {p}%',
	],
	darker: [
		'{c}, Darker {p}%',
		'{c}, plus sombre {p} %',
		'{c}, dunkler {p} %',
		'{c}, oscuro {p} %',
		'{c}，深色 {p}%',
	],
	background: ['Background {n}', 'Arrière-plan {n}', 'Hintergrund {n}', 'Fondo {n}', '背景 {n}'],
	text: ['Text {n}', 'Texte {n}', 'Text {n}', 'Texto {n}', '文字 {n}'],
	accent: ['Accent {n}', 'Accentuation {n}', 'Akzent {n}', 'Énfasis {n}', '着色 {n}'],
	darkRed: ['Dark Red', 'Rouge foncé', 'Dunkelrot', 'Rojo oscuro', '深红'],
	red: ['Red', 'Rouge', 'Rot', 'Rojo', '红色'],
	orange: ['Orange', 'Orange', 'Orange', 'Naranja', '橙色'],
	yellow: ['Yellow', 'Jaune', 'Gelb', 'Amarillo', '黄色'],
	lightGreen: ['Light Green', 'Vert clair', 'Hellgrün', 'Verde claro', '浅绿'],
	green: ['Green', 'Vert', 'Grün', 'Verde', '绿色'],
	lightBlue: ['Light Blue', 'Bleu clair', 'Hellblau', 'Azul claro', '浅蓝'],
	blue: ['Blue', 'Bleu', 'Blau', 'Azul', '蓝色'],
	darkBlue: ['Dark Blue', 'Bleu foncé', 'Dunkelblau', 'Azul oscuro', '深蓝'],
	purple: ['Purple', 'Violet', 'Lila', 'Púrpura', '紫色'],
} as const satisfies Record<string, readonly [string, string, string, string, string]>;

export type WordArtEditString = keyof typeof STRINGS;

export function wordArtEditText(
	locale: string,
	key: WordArtEditString,
	values: Record<string, string | number> = {},
): string {
	const index = LOCALES.indexOf(normalizeLocale(locale, LOCALES, 'en'));
	return Object.entries(values).reduce<string>(
		(text, [name, value]) => text.replace(`{${name}}`, String(value)),
		STRINGS[key][index] ?? STRINGS[key][0],
	);
}
