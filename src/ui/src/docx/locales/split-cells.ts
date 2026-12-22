import { enSplitCells } from './en-split-cells';

type Keys = keyof typeof enSplitCells;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enSplitCells).map((key, index) => [key, values[index]!]),
	) as Record<Keys, string>;
export const frSplitCells = fromValues([
	'Fusionner les cellules',
	'Fractionner les cellules',
	'Nombre de lignes',
	'Fractionnez la cellule en ce nombre de colonnes et de lignes.',
]);
export const deSplitCells = fromValues([
	'Zellen verbinden',
	'Zellen teilen',
	'Anzahl der Zeilen',
	'Teilen Sie die Zelle in diese Anzahl von Spalten und Zeilen.',
]);
export const esSplitCells = fromValues([
	'Combinar celdas',
	'Dividir celdas',
	'Número de filas',
	'Divida la celda en este número de columnas y filas.',
]);
export const zhSplitCells = fromValues([
	'合并单元格',
	'拆分单元格',
	'行数',
	'将单元格拆分为此数量的列和行。',
]);

export const jaSplitCells = fromValues([
	'セルを結合する',
	'セルの分割',
	'行数',
	'セルをこの数の列と行に分割します。',
]);

export const koSplitCells = fromValues([
	'셀 병합',
	'셀 분할',
	'행 개수',
	'셀을 이 개수의 열과 행으로 분할합니다.',
]);
