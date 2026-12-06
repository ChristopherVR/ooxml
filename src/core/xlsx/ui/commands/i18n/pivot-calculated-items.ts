import type { Translations } from './types';

/** Insert Calculated Item: French, German, Spanish and Simplified Chinese. */
export const PIVOT_CALCULATED_ITEM_STRINGS: Translations = {
	'Calculated Item': ['Élément calculé', 'Berechnetes Element', 'Elemento calculado', '计算项'],
	'Insert Calculated Item': [
		'Insérer un élément calculé',
		'Berechnetes Element einfügen',
		'Insertar elemento calculado',
		'插入计算项',
	],
	'Items:': ['Éléments :', 'Elemente:', 'Elementos:', '项：'],
	'Insert Item': ['Insérer un élément', 'Element einfügen', 'Insertar elemento', '插入项'],
	'Clear the formula to delete the calculated item.': [
		'Effacez la formule pour supprimer l’élément calculé.',
		'Löschen Sie die Formel, um das berechnete Element zu entfernen.',
		'Borre la fórmula para eliminar el elemento calculado.',
		'清除公式即可删除计算项。',
	],
	'Enter a unique item name and a formula over the items of its field.': [
		'Saisissez un nom d’élément unique et une formule portant sur les éléments de son champ.',
		'Geben Sie einen eindeutigen Elementnamen und eine Formel über die Elemente seines Felds ein.',
		'Escriba un nombre de elemento único y una fórmula sobre los elementos de su campo.',
		'请输入唯一的项名称和基于其字段各项的公式。',
	],
	'A calculated item cannot refer to itself.': [
		'Un élément calculé ne peut pas faire référence à lui-même.',
		'Ein berechnetes Element kann nicht auf sich selbst verweisen.',
		'Un elemento calculado no puede hacer referencia a sí mismo.',
		'计算项不能引用自身。',
	],
	'Calculated items need sum value fields and a PivotTable without groups, calculated fields, report filters or label and value filters.':
		[
			'Les éléments calculés nécessitent des champs de valeur en somme et un tableau croisé dynamique sans groupes, champs calculés, filtres de rapport ni filtres d’étiquette et de valeur.',
			'Berechnete Elemente erfordern Wertfelder mit Summe und eine PivotTable ohne Gruppierung, berechnete Felder, Berichtsfilter sowie Beschriftungs- und Wertfilter.',
			'Los elementos calculados requieren campos de valor con suma y una tabla dinámica sin agrupación, campos calculados, filtros de informe ni filtros de etiqueta y de valor.',
			'计算项要求值字段使用求和，且数据透视表没有分组、计算字段、报表筛选或标签和值筛选。',
		],
};
