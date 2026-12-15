/** Word's Compare Documents dialog. English keys, then French, German, Spanish and Simplified Chinese. */
const labels = {
	Back: ['Retour', 'Zurück', 'Atrás', '返回'],
	Compare: ['Comparer', 'Vergleichen', 'Comparar', '比较'],
	'Compare Documents': [
		'Comparer des documents',
		'Dokumente vergleichen',
		'Comparar documentos',
		'比较文档',
	],
	'Original document': ['Document original', 'Originaldokument', 'Documento original', '原文档'],
	'Revised document': [
		'Document révisé',
		'Überarbeitetes Dokument',
		'Documento revisado',
		'修订的文档',
	],
	'Use current document as': [
		'Utiliser le document actif comme',
		'Aktuelles Dokument verwenden als',
		'Usar el documento actual como',
		'将当前文档用作',
	],
	'Choose two files': [
		'Choisir deux fichiers',
		'Zwei Dateien auswählen',
		'Elegir dos archivos',
		'选择两个文件',
	],
	'Label changes with': [
		'Marquer les modifications de',
		'Änderungen kennzeichnen mit',
		'Marcar cambios con',
		'修订者',
	],
	'Show changes at': [
		'Afficher les modifications au niveau',
		'Änderungen anzeigen auf',
		'Mostrar cambios en',
		'显示修订级别',
	],
	'Word level': ['Mot', 'Wortebene', 'Nivel de palabra', '单词级别'],
	'Character level': ['Caractère', 'Zeichenebene', 'Nivel de carácter', '字符级别'],
	'Comparison settings': [
		'Paramètres de comparaison',
		'Vergleichseinstellungen',
		'Configuración de comparación',
		'比较设置',
	],
	'Headers and footers': [
		'En-têtes et pieds de page',
		'Kopf- und Fußzeilen',
		'Encabezados y pies de página',
		'页眉和页脚',
	],
	'Footnotes and endnotes': [
		'Notes de bas de page et de fin',
		'Fußnoten und Endnoten',
		'Notas al pie y al final',
		'脚注和尾注',
	],
	'Text boxes': ['Zones de texte', 'Textfelder', 'Cuadros de texto', '文本框'],
	Moves: ['Déplacements', 'Verschiebungen', 'Movimientos', '移动'],
	'Paragraph formatting': [
		'Mise en forme des paragraphes',
		'Absatzformatierung',
		'Formato de párrafo',
		'段落格式',
	],
	'Table formatting': [
		'Mise en forme des tableaux',
		'Tabellenformatierung',
		'Formato de tabla',
		'表格格式',
	],
	Sections: ['Sections', 'Abschnitte', 'Secciones', '节'],
	'Existing revisions are accepted in the comparison copy. Both source documents stay unchanged.': [
		'Les révisions existantes sont acceptées dans la copie de comparaison. Les deux documents sources restent inchangés.',
		'Vorhandene Änderungen werden in der Vergleichskopie angenommen. Beide Quelldokumente bleiben unverändert.',
		'Las revisiones existentes se aceptan en la copia de comparación. Los dos documentos de origen se mantienen intactos.',
		'现有修订将在比较副本中被接受。两个源文档均保持不变。',
	],
	'Comparing documents…': [
		'Comparaison en cours…',
		'Dokumente werden verglichen…',
		'Comparando documentos…',
		'正在比较文档…',
	],
	'Choose an unencrypted DOCX file for each document.': [
		'Choisissez un fichier DOCX non chiffré pour chaque document.',
		'Wählen Sie für jedes Dokument eine unverschlüsselte DOCX-Datei aus.',
		'Elija un archivo DOCX sin cifrar para cada documento.',
		'请为每个文档选择未加密的 DOCX 文件。',
	],
	'Unable to compare these documents. Check that both files are valid DOCX documents.': [
		'Comparaison impossible. Vérifiez que les deux fichiers sont des documents DOCX valides.',
		'Vergleich fehlgeschlagen. Überprüfen Sie, ob beide Dateien gültige DOCX-Dokumente sind.',
		'No se pueden comparar los documentos. Compruebe que ambos archivos son documentos DOCX válidos.',
		'无法比较这些文档。请检查两个文件是否都是有效的 DOCX 文档。',
	],
	'Download comparison': [
		'Télécharger la comparaison',
		'Vergleich herunterladen',
		'Descargar comparación',
		'下载比较结果',
	],
	'Body text preview': [
		'Aperçu du corps du texte',
		'Vorschau des Haupttexts',
		'Vista previa del texto principal',
		'正文预览',
	],
	'Skipped or partly compared': [
		'Ignoré ou partiellement comparé',
		'Ausgelassen oder teilweise verglichen',
		'Omitido o comparado parcialmente',
		'已跳过或部分比较',
	],
	'Insertions: {i}   Deletions: {d}   Formatting changes: {f}': [
		'Insertions : {i}   Suppressions : {d}   Modifications de mise en forme : {f}',
		'Einfügungen: {i}   Löschungen: {d}   Formatänderungen: {f}',
		'Inserciones: {i}   Eliminaciones: {d}   Cambios de formato: {f}',
		'插入：{i}   删除：{d}   格式更改：{f}',
	],
} as const;

export function compareLabels(column?: 0 | 1 | 2 | 3) {
	return Object.fromEntries(
		Object.entries(labels).map(([name, values]) => [
			name,
			column === undefined ? name : values[column],
		]),
	) as Record<keyof typeof labels, string>;
}
