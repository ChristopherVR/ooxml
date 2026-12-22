import { enFindStories } from './en-find-stories';

// Find and Replace: the story a match is in (Word's story names, and its "-Section n-" suffix),
// the Find In choices, and the Navigation pane's search and Results list.
type Keys = keyof typeof enFindStories;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enFindStories).map((key, index) => [key, values[index]!]),
	) as Record<Keys, string>;
export const frFindStories = fromValues([
	'Document principal',
	'Zones de texte',
	'-Section {section}-',
	'Emplacement de la recherche',
	'Rechercher dans',
	'Tout le document',
	'En-têtes et pieds de page',
	'Rechercher dans le document',
	'Résultats',
	'{count} résultats',
	'1 résultat',
]);
export const deFindStories = fromValues([
	'Hauptdokument',
	'Textfelder',
	'-Abschnitt {section}-',
	'Suchort',
	'Suchen in',
	'Gesamtes Dokument',
	'Kopf- und Fußzeilen',
	'Dokument durchsuchen',
	'Ergebnisse',
	'{count} Ergebnisse',
	'1 Ergebnis',
]);
export const esFindStories = fromValues([
	'Documento principal',
	'Cuadros de texto',
	'-Sección {section}-',
	'Ubicación de la búsqueda',
	'Buscar en',
	'Todo el documento',
	'Encabezados y pies de página',
	'Buscar en el documento',
	'Resultados',
	'{count} resultados',
	'1 resultado',
]);
export const zhFindStories = fromValues([
	'主文档',
	'文本框',
	'-第 {section} 节-',
	'搜索位置',
	'查找范围',
	'整个文档',
	'页眉和页脚',
	'搜索文档',
	'结果',
	'{count} 个结果',
	'1 个结果',
]);
