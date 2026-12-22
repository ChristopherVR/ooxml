// The Accessibility pane's own words. They load with the pane, so none of them is in the editor's
// first download. English keys, then French, German, Spanish and Simplified Chinese.
import type { EditorLocale } from '../localization';

const text = {
	'Inspection Results': [
		'Résultats de l’inspection',
		'Prüfergebnisse',
		'Resultados de la inspección',
		'检查结果',
	],
	'No accessibility issues found in the document body.': [
		'Aucun problème d’accessibilité détecté dans le corps du document.',
		'Keine Probleme mit der Barrierefreiheit im Haupttext gefunden.',
		'No se encontraron problemas de accesibilidad en el cuerpo del documento.',
		'未在文档正文中发现辅助功能问题。',
	],
	'Headers, footers, notes and text boxes are not checked.': [
		'Les en-têtes, pieds de page, notes et zones de texte ne sont pas vérifiés.',
		'Kopf- und Fußzeilen, Fuß- und Endnoten sowie Textfelder werden nicht geprüft.',
		'No se comprueban los encabezados, pies de página, notas ni cuadros de texto.',
		'不检查页眉、页脚、脚注、尾注和文本框。',
	],
	'Errors ({count})': [
		'Erreurs ({count})',
		'Fehler ({count})',
		'Errores ({count})',
		'错误 ({count})',
	],
	'Warnings ({count})': [
		'Avertissements ({count})',
		'Warnungen ({count})',
		'Advertencias ({count})',
		'警告 ({count})',
	],
	'Tips ({count})': [
		'Conseils ({count})',
		'Tipps ({count})',
		'Sugerencias ({count})',
		'提示 ({count})',
	],
	'Some results are not listed. Fix the ones shown, then the pane checks again.': [
		'Certains résultats ne sont pas listés. Corrigez ceux affichés, puis le volet vérifie à nouveau.',
		'Einige Ergebnisse werden nicht aufgeführt. Beheben Sie die angezeigten, dann prüft der Bereich erneut.',
		'Algunos resultados no aparecen. Corrija los mostrados y el panel volverá a comprobar.',
		'部分结果未列出。请先修复所显示的问题，窗格将重新检查。',
	],
	'Missing alt text: {name}': [
		'Texte de remplacement manquant : {name}',
		'Alternativtext fehlt: {name}',
		'Falta el texto alternativo: {name}',
		'缺少替换文字：{name}',
	],
	'No header row specified: {name}': [
		'Aucune ligne d’en-tête spécifiée : {name}',
		'Keine Kopfzeile angegeben: {name}',
		'No se especificó fila de encabezado: {name}',
		'未指定标题行：{name}',
	],
	'Content control without a title: {name}': [
		'Contrôle de contenu sans titre : {name}',
		'Inhaltssteuerelement ohne Titel: {name}',
		'Control de contenido sin título: {name}',
		'内容控件没有标题：{name}',
	],
	'Merged, split or nested table cells: {name}': [
		'Cellules de tableau fusionnées, fractionnées ou imbriquées : {name}',
		'Verbundene, geteilte oder verschachtelte Tabellenzellen: {name}',
		'Celdas de tabla combinadas, divididas o anidadas: {name}',
		'合并、拆分或嵌套的表格单元格：{name}',
	],
	'Hard-to-read text contrast: {name}': [
		'Contraste du texte difficile à lire : {name}',
		'Schwer lesbarer Textkontrast: {name}',
		'Contraste de texto difícil de leer: {name}',
		'文本对比度难以阅读：{name}',
	],
	'No heading styles. Apply Heading 1, 2 or 3 to section titles.': [
		'Aucun style de titre. Appliquez Titre 1, 2 ou 3 aux titres de section.',
		'Keine Überschriftenformate. Weisen Sie Abschnittstiteln Überschrift 1, 2 oder 3 zu.',
		'No hay estilos de título. Aplique Título 1, 2 o 3 a los títulos de sección.',
		'没有标题样式。请对各节标题应用“标题 1”“标题 2”或“标题 3”。',
	],
	Object: ['Objet', 'Objekt', 'Objeto', '对象'],
	Table: ['Tableau', 'Tabelle', 'Tabla', '表格'],
	'Empty control': ['Contrôle vide', 'Leeres Steuerelement', 'Control vacío', '空控件'],
	'Add Alt Text': [
		'Ajouter un texte de remplacement',
		'Alternativtext hinzufügen',
		'Agregar texto alternativo',
		'添加替换文字',
	],
	'Turn On Header Row': [
		'Activer la ligne d’en-tête',
		'Kopfzeile einschalten',
		'Activar fila de encabezado',
		'启用标题行',
	],
	'Add Title': ['Ajouter un titre', 'Titel hinzufügen', 'Agregar título', '添加标题'],
	'Use Readable Text Color': [
		'Utiliser une couleur de texte lisible',
		'Lesbare Textfarbe verwenden',
		'Usar un color de texto legible',
		'使用易读的文字颜色',
	],
} as const;

export type AccessibilityText = keyof typeof text;
const COLUMN: Partial<Record<EditorLocale, 0 | 1 | 2 | 3>> = { fr: 0, de: 1, es: 2, 'zh-CN': 3 };

export function accessibilityText(
	locale: EditorLocale,
	key: AccessibilityText,
	values: Readonly<Record<string, string | number>> = {},
): string {
	const column = COLUMN[locale];
	const template: string = column === undefined ? key : text[key][column];
	return template.replaceAll(/\{(\w+)\}/gu, (match, name: string) => String(values[name] ?? match));
}
