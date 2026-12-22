import { enNavigation } from './en-navigation';

type Keys = keyof typeof enNavigation;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enNavigation).map((key, index) => [key, values[index]!]),
	) as Record<Keys, string>;
export const frNavigation = fromValues([
	'Volet de navigation',
	'Navigation',
	'Titres',
	'Fermer le volet de navigation',
	'Développer le titre',
	'Réduire le titre',
	'Appliquez un style de titre pour afficher les titres du document ici.',
]);
export const deNavigation = fromValues([
	'Navigationsbereich',
	'Navigation',
	'Überschriften',
	'Navigationsbereich schließen',
	'Überschrift erweitern',
	'Überschrift reduzieren',
	'Wenden Sie eine Überschriftenformatvorlage an, um hier Dokumentüberschriften anzuzeigen.',
]);
export const esNavigation = fromValues([
	'Panel de navegación',
	'Navegación',
	'Títulos',
	'Cerrar el panel de navegación',
	'Expandir título',
	'Contraer título',
	'Aplique un estilo de título para ver aquí los títulos del documento.',
]);
export const zhNavigation = fromValues([
	'导航窗格',
	'导航',
	'标题',
	'关闭导航窗格',
	'展开标题',
	'折叠标题',
	'应用标题样式以在此处查看文档标题。',
]);

export const jaNavigation = fromValues([
	'ナビゲーション ウィンドウ',
	'ナビゲーション',
	'見出し',
	'ナビゲーション ウィンドウを閉じる',
	'見出しを展開',
	'見出しを折りたたむ',
	'見出しスタイルを適用すると、ここに文書の見出しが表示されます。',
]);

export const koNavigation = fromValues([
	'탐색 창',
	'탐색',
	'제목',
	'탐색 창 닫기',
	'제목 확장',
	'제목 축소',
	'제목 스타일을 적용하면 여기에 문서 제목이 표시됩니다.',
]);
