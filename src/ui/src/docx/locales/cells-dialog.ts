// Table > Delete Cells and Insert Cells (Word's shift-cells dialogs).
export const enCellsDialog = {
	'Delete cells': 'Delete cells',
	'Insert cells': 'Insert cells',
	'Shift cells left': 'Shift cells left',
	'Shift cells up': 'Shift cells up',
	'Delete entire row': 'Delete entire row',
	'Delete entire column': 'Delete entire column',
	'Shift cells right': 'Shift cells right',
	'Shift cells down': 'Shift cells down',
	'Insert entire row': 'Insert entire row',
	'Insert entire column': 'Insert entire column',
	'Merge cells before split': 'Merge cells before split',
} as const;
type Keys = keyof typeof enCellsDialog;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enCellsDialog).map((key, index) => [key, values[index]!]),
	) as Record<Keys, string>;
export const frCellsDialog = fromValues([
	'Supprimer les cellules',
	'Insérer des cellules',
	'Décaler les cellules vers la gauche',
	'Décaler les cellules vers le haut',
	'Supprimer toute la ligne',
	'Supprimer toute la colonne',
	'Décaler les cellules vers la droite',
	'Décaler les cellules vers le bas',
	'Insérer une ligne entière',
	'Insérer une colonne entière',
	'Fusionner les cellules avant le fractionnement',
]);
export const deCellsDialog = fromValues([
	'Zellen löschen',
	'Zellen einfügen',
	'Zellen nach links verschieben',
	'Zellen nach oben verschieben',
	'Ganze Zeile löschen',
	'Ganze Spalte löschen',
	'Zellen nach rechts verschieben',
	'Zellen nach unten verschieben',
	'Ganze Zeile einfügen',
	'Ganze Spalte einfügen',
	'Zellen vor dem Teilen verbinden',
]);
export const esCellsDialog = fromValues([
	'Eliminar celdas',
	'Insertar celdas',
	'Desplazar las celdas hacia la izquierda',
	'Desplazar las celdas hacia arriba',
	'Eliminar toda la fila',
	'Eliminar toda la columna',
	'Desplazar las celdas hacia la derecha',
	'Desplazar las celdas hacia abajo',
	'Insertar toda una fila',
	'Insertar toda una columna',
	'Combinar celdas antes de dividir',
]);
export const zhCellsDialog = fromValues([
	'删除单元格',
	'插入单元格',
	'右侧单元格左移',
	'下方单元格上移',
	'删除整行',
	'删除整列',
	'活动单元格右移',
	'活动单元格下移',
	'整行插入',
	'整列插入',
	'拆分前合并单元格',
]);
