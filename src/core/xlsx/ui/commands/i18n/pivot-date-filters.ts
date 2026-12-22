import type { Translations } from './types';

/** The Date Filters of the Filter PivotTable Field dialog: French, German, Spanish and Chinese. */
export const PIVOT_DATE_FILTER_STRINGS: Translations = {
	'Before Or Equal To...': [
		'Avant ou égal à...',
		'Vor oder gleich...',
		'Antes de o igual a...',
		'早于或等于...',
		'指定の値より前または等しい...',
		'이전 또는 같음...',
	],
	'After Or Equal To...': [
		'Après ou égal à...',
		'Nach oder gleich...',
		'Después de o igual a...',
		'晚于或等于...',
		'指定の値より後または等しい...',
		'이후 또는 같음...',
	],
	'Not Between...': [
		'Pas entre...',
		'Nicht zwischen...',
		'No está entre...',
		'不介于...',
		'指定の範囲外...',
		'해당 범위에 없음...',
	],
	'Whole Days': ['Jours entiers', 'Ganze Tage', 'Días completos', '整天', '終日', '전체 일'],
	'Enter valid dates for the date filter.': [
		'Saisissez des dates valides pour le filtre chronologique.',
		'Geben Sie gültige Datumsangaben für den Datumsfilter ein.',
		'Escriba fechas válidas para el filtro de fecha.',
		'请为日期筛选输入有效日期。',
		'日付フィルターに有効な日付を入力してください。',
		'날짜 필터에 올바른 날짜를 입력하세요.',
	],
	'Choose a date field on the rows or columns of the PivotTable to filter.': [
		'Choisissez un champ de date en ligne ou en colonne du tableau croisé dynamique à filtrer.',
		'Wählen Sie ein Datumsfeld in den Zeilen oder Spalten der PivotTable zum Filtern aus.',
		'Elija un campo de fecha de las filas o columnas de la tabla dinámica para filtrar.',
		'请选择数据透视表行或列中要筛选的日期字段。',
		'フィルターするピボットテーブルの行または列の日付フィールドを選択してください。',
		'필터링할 피벗 테이블의 행 또는 열에서 날짜 필드를 선택하세요.',
	],
	'A field filtered by a timeline cannot also take a date filter.': [
		'Un champ filtré par une chronologie ne peut pas recevoir aussi un filtre chronologique.',
		'Ein durch eine Zeitachse gefiltertes Feld kann nicht zusätzlich einen Datumsfilter erhalten.',
		'Un campo filtrado por una escala de tiempo no admite además un filtro de fecha.',
		'已由日程表筛选的字段不能再添加日期筛选。',
		'タイムラインでフィルターされているフィールドに、日付フィルターを追加することはできません。',
		'시간 표시 막대로 필터링한 필드에는 날짜 필터를 함께 사용할 수 없습니다.',
	],
};
