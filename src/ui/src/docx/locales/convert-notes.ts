import { enConvertNotes } from './en-convert-notes';

type Keys = keyof typeof enConvertNotes;
const fromValues = (values: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enConvertNotes).map((key, index) => [key, values[index]!]),
	) as Record<Keys, string>;
export const frConvertNotes = fromValues([
	'Convertir les notes',
	'Convertir les notes…',
	'Convertir les notes',
	'Convertir toutes les notes de bas de page en notes de fin',
	'Convertir toutes les notes de fin en notes de bas de page',
	'Permuter notes de bas de page et notes de fin',
	'Convertir en note de fin',
	'Convertir en note de bas de page',
]);
export const deConvertNotes = fromValues([
	'Fußnoten/Endnoten konvertieren',
	'Konvertieren…',
	'Fußnoten/Endnoten konvertieren',
	'Alle Fußnoten in Endnoten umwandeln',
	'Alle Endnoten in Fußnoten umwandeln',
	'Fuß- und Endnoten vertauschen',
	'In Endnote umwandeln',
	'In Fußnote umwandeln',
]);
export const esConvertNotes = fromValues([
	'Convertir notas',
	'Convertir notas…',
	'Convertir notas',
	'Convertir todas las notas al pie en notas al final',
	'Convertir todas las notas al final en notas al pie',
	'Intercambiar notas al pie y notas al final',
	'Convertir en nota al final',
	'Convertir en nota al pie',
]);
export const zhConvertNotes = fromValues([
	'转换注释',
	'转换注释…',
	'转换注释',
	'脚注全部转换成尾注',
	'尾注全部转换成脚注',
	'脚注和尾注相互转换',
	'转换为尾注',
	'转换为脚注',
]);

export const jaConvertNotes = fromValues([
	'脚注の変更',
	'脚注の変更…',
	'脚注の変更',
	'すべての脚注を文末脚注に変更する',
	'すべての文末脚注を脚注に変更する',
	'脚注と文末脚注を入れ替える',
	'文末脚注に変換',
	'脚注に変換',
]);

export const koConvertNotes = fromValues([
	'주석 변환',
	'주석 변환…',
	'주석 변환',
	'모든 각주를 미주로 변환',
	'모든 미주를 각주로 변환',
	'각주와 미주 바꾸기',
	'미주로 변환',
	'각주로 변환',
]);
