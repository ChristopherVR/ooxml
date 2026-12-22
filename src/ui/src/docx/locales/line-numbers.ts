import { enLineNumbers } from './en-line-numbers';

type Keys = keyof typeof enLineNumbers;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enLineNumbers).map((key, index) => [key, values[index]!]),
	) as Record<Keys, string>;
export const frLineNumbers = fromValues([
	'Ajouter la numérotation des lignes',
	'Distance automatique du texte',
	'Commencer à',
	'Incrément',
	'Distance du texte (pouces)',
	'Numérotation',
	'Supprimer les numéros de ligne',
	'Supprimer pour le paragraphe actif',
	'Options de numérotation des lignes…',
	'Saisissez des entiers de 1 à 32767 et une distance de 0 à 22 pouces.',
]);
export const deLineNumbers = fromValues([
	'Zeilennummern hinzufügen',
	'Automatischer Abstand zum Text',
	'Beginnen mit',
	'Zählintervall',
	'Abstand zum Text (Zoll)',
	'Nummerierung',
	'Zeilennummern unterdrücken',
	'Für aktuellen Absatz unterdrücken',
	'Zeilennummerierungsoptionen…',
	'Geben Sie ganze Zahlen von 1 bis 32767 und einen Abstand von 0 bis 22 Zoll ein.',
]);
export const esLineNumbers = fromValues([
	'Agregar números de línea',
	'Distancia automática del texto',
	'Iniciar en',
	'Contar por',
	'Distancia del texto (pulgadas)',
	'Numeración',
	'Suprimir números de línea',
	'Suprimir para el párrafo actual',
	'Opciones de numeración de líneas…',
	'Introduzca enteros de 1 a 32767 y una distancia de 0 a 22 pulgadas.',
]);
export const zhLineNumbers = fromValues([
	'添加行号',
	'自动设置距正文的距离',
	'起始编号',
	'编号间隔',
	'距正文（英寸）',
	'编号',
	'取消行号',
	'取消当前段落的行号',
	'行编号选项…',
	'请输入 1 到 32767 的整数及 0 到 22 英寸的距离。',
]);

export const jaLineNumbers = fromValues([
	'行番号を追加する',
	'本文との距離を自動設定する',
	'開始番号',
	'行番号の増分',
	'本文との距離 (インチ)',
	'段落番号',
	'行番号を表示しない',
	'現在の段落には番号を付けない',
	'行番号オプション…',
	'1 ～ 32767 の整数と、0 ～ 22 インチの距離を入力してください。',
]);

export const koLineNumbers = fromValues([
	'줄 번호 추가',
	'텍스트와의 거리 자동',
	'시작 번호',
	'번호 간격',
	'텍스트와의 거리(인치)',
	'번호 매기기',
	'줄 번호 표시 안 함',
	'현재 단락에서 표시 안 함',
	'줄 번호 옵션…',
	'1~32767의 정수와 0~22인치의 거리를 입력하세요.',
]);
