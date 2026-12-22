import { enColumns } from './en-columns';

type Keys = keyof typeof enColumns;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(Object.keys(enColumns).map((key, index) => [key, values[index]!])) as Record<
		Keys,
		string
	>;
export const frColumns = fromValues([
	'Colonne',
	'Autres colonnes…',
	'Largeur de colonne identique',
	'Ligne séparatrice',
	'Nombre de colonnes',
	'Largeur de colonne (pouces)',
	'Espacement des colonnes (pouces)',
	'Les largeurs inégales sont conservées. Sélectionnez Largeur de colonne identique pour les remplacer par des colonnes égales.',
	'Saisissez un nombre entier de colonnes et un espacement laissant au moins 0,5 pouce par colonne.',
]);
export const deColumns = fromValues([
	'Spalte',
	'Weitere Spalten…',
	'Gleiche Spaltenbreite',
	'Zwischenlinie',
	'Spaltenanzahl',
	'Spaltenbreite (Zoll)',
	'Spaltenabstand (Zoll)',
	'Ungleiche Spaltenbreiten bleiben erhalten. Wählen Sie Gleiche Spaltenbreite, um sie durch gleiche Spalten zu ersetzen.',
	'Geben Sie eine ganze Spaltenanzahl und einen Abstand ein, der jeder Spalte mindestens 0,5 Zoll lässt.',
]);
export const esColumns = fromValues([
	'Columna',
	'Más columnas…',
	'Columnas de igual ancho',
	'Línea entre columnas',
	'Número de columnas',
	'Ancho de columna (pulgadas)',
	'Espaciado de columnas (pulgadas)',
	'Se conservan los anchos desiguales. Seleccione Columnas de igual ancho para sustituirlas por columnas iguales.',
	'Escriba columnas enteras y un espaciado que deje al menos 0,5 pulgadas para cada columna.',
]);
export const zhColumns = fromValues([
	'栏',
	'更多分栏…',
	'栏宽相等',
	'分隔线',
	'栏数',
	'栏宽（英寸）',
	'栏间距（英寸）',
	'将保留不等栏宽。选择“栏宽相等”可将其替换为等宽分栏。',
	'请输入整数栏数和间距，确保每栏至少有 0.5 英寸宽。',
]);

export const jaColumns = fromValues([
	'段',
	'段の詳細設定…',
	'段の幅をすべて同じにする',
	'境界線を引く',
	'段数',
	'段の幅 (インチ)',
	'段の間隔 (インチ)',
	'異なる段の幅は保持されます。同じ幅の段に置き換えるには、[段の幅をすべて同じにする] を選択してください。',
	'段数は整数で入力し、各段が 0.5 インチ以上になる間隔を指定してください。',
]);

export const koColumns = fromValues([
	'단',
	'기타 단…',
	'단 너비를 같게',
	'경계선 삽입',
	'단 개수',
	'단 너비(인치)',
	'단 간격(인치)',
	'너비가 서로 다른 단은 유지됩니다. 같은 너비의 단으로 바꾸려면 [단 너비를 같게]를 선택하세요.',
	'단 수는 정수로 입력하고 각 단이 0.5인치 이상 남는 간격을 지정하세요.',
]);
