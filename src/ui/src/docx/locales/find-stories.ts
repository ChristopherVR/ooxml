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

export const jaFindStories = fromValues([
	'メイン文書',
	'テキスト ボックス',
	'-セクション {section}-',
	'検索する場所',
	'検索する範囲',
	'文書全体',
	'ヘッダーとフッター',
	'文書の検索',
	'結果',
	'{count} 件の結果',
	'1 件の結果',
]);

export const koFindStories = fromValues([
	'주 문서',
	'텍스트 상자',
	'-{section}구역-',
	'검색 위치',
	'찾는 위치',
	'전체 문서',
	'머리글 및 바닥글',
	'문서 검색',
	'결과',
	'결과 {count}개',
	'결과 1개',
]);
