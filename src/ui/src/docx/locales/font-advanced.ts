import { enFontAdvanced } from './en-font-advanced';

type Keys = keyof typeof enFontAdvanced;
const values = (items: string[]): Record<Keys, string> =>
	Object.fromEntries(
		Object.keys(enFontAdvanced).map((key, index) => [key, items[index]!]),
	) as Record<Keys, string>;
export const frFontAdvanced = values([
	'Paramètres avancés',
	'Échelle (%)',
	'Décalage vers le haut',
	'Décalage vers le bas',
	'Décalage (points)',
	'Crénage',
	'Points et plus',
	'Vérifiez la mise en forme avancée en mode Mise en page.',
]);
export const deFontAdvanced = values([
	'Erweitert',
	'Skalieren (%)',
	'Höhergestellt',
	'Tiefergestellt',
	'Versatz (Punkte)',
	'Unterschneidung für Schriftarten',
	'Punkte und mehr',
	'Prüfen Sie die erweiterte Formatierung im Drucklayout.',
]);
export const esFontAdvanced = values([
	'Avanzado',
	'Escala (%)',
	'Elevado',
	'Disminuido',
	'Posición en (puntos)',
	'Interletraje para fuentes',
	'Puntos o más',
	'Revise el formato avanzado en Diseño de impresión.',
]);
export const zhFontAdvanced = values([
	'高级',
	'缩放 (%)',
	'提升',
	'降低',
	'位置值（磅）',
	'为字体调整字距',
	'磅及以上',
	'请在打印布局中检查高级格式。',
]);

export const jaFontAdvanced = values([
	'詳細設定',
	'倍率 (%)',
	'上げる',
	'下げる',
	'位置 (pt)',
	'カーニングを行う',
	'pt 以上',
	'印刷レイアウトで詳細な書式を確認してください。',
]);

export const koFontAdvanced = values([
	'고급',
	'장평(%)',
	'올림',
	'내림',
	'위치 값(pt)',
	'글꼴에 커닝 적용',
	'pt 이상',
	'인쇄 모양에서 고급 서식을 검토하세요.',
]);
