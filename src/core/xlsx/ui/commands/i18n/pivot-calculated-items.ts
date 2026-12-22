import type { Translations } from './types';

/** Insert Calculated Item: French, German, Spanish and Simplified Chinese. */
export const PIVOT_CALCULATED_ITEM_STRINGS: Translations = {
	'Calculated Item': ['Élément calculé', 'Berechnetes Element', 'Elemento calculado', '计算项'],
	'The calculated items of this PivotTable need too many calculations.': [
		'Les éléments calculés de ce tableau croisé dynamique demandent trop de calculs.',
		'Die berechneten Elemente dieser PivotTable erfordern zu viele Berechnungen.',
		'Los elementos calculados de esta tabla dinámica requieren demasiados cálculos.',
		'此数据透视表的计算项需要的计算量过大。',
	],
	'Insert Calculated Item': [
		'Insérer un élément calculé',
		'Berechnetes Element einfügen',
		'Insertar elemento calculado',
		'插入计算项',
	],
	'Items:': ['Éléments :', 'Elemente:', 'Elementos:', '项：'],
	'Default formula': ['Formule par défaut', 'Standardformel', 'Fórmula predeterminada', '默认公式'],
	'Formula scope:': [
		'Portée de la formule :',
		'Formelbereich:',
		'Ámbito de la fórmula:',
		'公式范围:',
	],
	'New intersection': [
		'Nouvelle intersection',
		'Neuer Schnittpunkt',
		'Nueva intersección',
		'新建交叉点',
	],
	'Choose at least one item and enter a formula.': [
		'Choisissez au moins un élément et saisissez une formule.',
		'Wählen Sie mindestens ein Element aus und geben Sie eine Formel ein.',
		'Elija al menos un elemento y escriba una fórmula.',
		'请至少选择一个项并输入公式。',
	],
	'Clear an override to use the default formula. Clear the default to delete the item.': [
		'Effacez la formule spécifique pour rétablir la formule par défaut. Effacez la formule par défaut pour supprimer l’élément.',
		'Löschen Sie die abweichende Formel, um die Standardformel zu verwenden. Löschen Sie die Standardformel, um das Element zu entfernen.',
		'Borre la fórmula específica para usar la predeterminada. Borre la predeterminada para eliminar el elemento.',
		'清除特定公式可恢复默认公式。清除默认公式可删除此项。',
	],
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
	'Choose an ungrouped source field for calculated items.': [
		'Choisissez un champ source non groupé pour les éléments calculés.',
		'Wählen Sie ein nicht gruppiertes Quellfeld für berechnete Elemente.',
		'Elija un campo de origen sin agrupar para los elementos calculados.',
		'请为计算项选择未分组的源字段。',
	],
	'The source no longer contains a calculated item field.': [
		'La source ne contient plus un champ utilisé par des éléments calculés.',
		'Ein Feld mit berechneten Elementen fehlt in der Datenquelle.',
		'El origen ya no contiene un campo con elementos calculados.',
		'数据源中缺少包含计算项的字段。',
	],
	'A calculated item cannot refer to itself.': [
		'Un élément calculé ne peut pas faire référence à lui-même.',
		'Ein berechnetes Element kann nicht auf sich selbst verweisen.',
		'Un elemento calculado no puede hacer referencia a sí mismo.',
		'计算项不能引用自身。',
	],
	'A PivotTable with calculated items can only add value fields that use Sum.': [
		'Un tableau croisé dynamique avec des éléments calculés n’accepte que de nouveaux champs de valeur utilisant la somme.',
		'Eine PivotTable mit berechneten Elementen kann nur neue Wertfelder mit der Funktion Summe aufnehmen.',
		'Una tabla dinámica con elementos calculados solo admite nuevos campos de valor que usen Suma.',
		'含有计算项的数据透视表只能添加使用求和的值字段。',
	],
};
