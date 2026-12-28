import { interpolate } from 'ooxml-core/i18n';
import type { VisioLocale } from '../ribbon-locale';

export type LayerTranslate = (text: string, values?: Record<string, string>) => string;

/**
 * Wording of the Layer Properties dialog, keyed by the English text; it loads with the dialog. Not
 * reviewed by native speakers.
 */
export const LAYER_STRINGS: Readonly<
	Record<Exclude<VisioLocale, 'en'>, Readonly<Record<string, string>>>
> = {
	de: {
		'Layer Properties': 'Ebeneneigenschaften',
		OK: 'OK',
		Cancel: 'Abbrechen',
		Name: 'Name',
		Visible: 'Sichtbar',
		Print: 'Drucken',
		Lock: 'Sperren',
		Color: 'Farbe',
		'Transparency (%)': 'Transparenz (%)',
		Layer: 'Ebene',
		'{page} (background)': '{page} (Hintergrund)',
		'{layer}: {flag}': '{layer}: {flag}',
		'{layer}: Color, {color}': '{layer}: Farbe, {color}',
		'{layer}: Transparency (%)': '{layer}: Transparenz (%)',
		'No Color': 'Keine Farbe',
		'More Colors...': 'Weitere Farben...',
		'This drawing is read-only: Visible changes how it is shown here and is not saved.':
			'Diese Zeichnung ist schreibgeschützt: „Sichtbar“ ändert nur die Anzeige hier und wird nicht gespeichert.',
		'This page has no layers. Use Assign to Layer to add one.':
			'Diese Seite hat keine Ebenen. Fügen Sie mit „Ebene zuweisen“ eine hinzu.',
		'Enter a transparency from 0 to 100 percent.':
			'Geben Sie eine Transparenz von 0 bis 100 Prozent ein.',
		'Updated {count} layers.': '{count} Ebenen wurden aktualisiert.',
		'Updated 1 layer.': '1 Ebene wurde aktualisiert.',
	},
	es: {
		'Layer Properties': 'Propiedades de capa',
		OK: 'Aceptar',
		Cancel: 'Cancelar',
		Name: 'Nombre',
		Visible: 'Visible',
		Print: 'Imprimir',
		Lock: 'Bloquear',
		Color: 'Color',
		'Transparency (%)': 'Transparencia (%)',
		Layer: 'Capa',
		'{page} (background)': '{page} (fondo)',
		'{layer}: {flag}': '{layer}: {flag}',
		'{layer}: Color, {color}': '{layer}: color, {color}',
		'{layer}: Transparency (%)': '{layer}: transparencia (%)',
		'No Color': 'Sin color',
		'More Colors...': 'Más colores...',
		'This drawing is read-only: Visible changes how it is shown here and is not saved.':
			'Este dibujo es de solo lectura: Visible solo cambia cómo se muestra aquí y no se guarda.',
		'This page has no layers. Use Assign to Layer to add one.':
			'Esta página no tiene capas. Use Asignar a capa para agregar una.',
		'Enter a transparency from 0 to 100 percent.':
			'Escriba una transparencia de 0 a 100 por ciento.',
		'Updated {count} layers.': 'Se actualizaron {count} capas.',
		'Updated 1 layer.': 'Se actualizó 1 capa.',
	},
	fr: {
		'Layer Properties': 'Propriétés du calque',
		OK: 'OK',
		Cancel: 'Annuler',
		Name: 'Nom',
		Visible: 'Visible',
		Print: 'Imprimer',
		Lock: 'Verrouiller',
		Color: 'Couleur',
		'Transparency (%)': 'Transparence (%)',
		Layer: 'Calque',
		'{page} (background)': '{page} (arrière-plan)',
		'{layer}: {flag}': '{layer} : {flag}',
		'{layer}: Color, {color}': '{layer} : couleur, {color}',
		'{layer}: Transparency (%)': '{layer} : transparence (%)',
		'No Color': 'Aucune couleur',
		'More Colors...': 'Autres couleurs...',
		'This drawing is read-only: Visible changes how it is shown here and is not saved.':
			'Ce dessin est en lecture seule : Visible change seulement son affichage ici et n’est pas enregistré.',
		'This page has no layers. Use Assign to Layer to add one.':
			'Cette page n’a aucun calque. Utilisez Attribuer au calque pour en ajouter un.',
		'Enter a transparency from 0 to 100 percent.': 'Entrez une transparence de 0 à 100 pour cent.',
		'Updated {count} layers.': '{count} calques ont été mis à jour.',
		'Updated 1 layer.': '1 calque a été mis à jour.',
	},
	ja: {
		'Layer Properties': 'レイヤーのプロパティ',
		OK: 'OK',
		Cancel: 'キャンセル',
		Name: '名前',
		Visible: '表示',
		Print: '印刷',
		Lock: 'ロック',
		Color: '色',
		'Transparency (%)': '透明度 (%)',
		Layer: 'レイヤー',
		'{page} (background)': '{page} (背景)',
		'{layer}: {flag}': '{layer}: {flag}',
		'{layer}: Color, {color}': '{layer}: 色、{color}',
		'{layer}: Transparency (%)': '{layer}: 透明度 (%)',
		'No Color': '色なし',
		'More Colors...': 'その他の色...',
		'This drawing is read-only: Visible changes how it is shown here and is not saved.':
			'この図面は読み取り専用です。[表示] はここでの表示だけを変え、保存されません。',
		'This page has no layers. Use Assign to Layer to add one.':
			'このページにはレイヤーがありません。[レイヤーの割り当て] で追加してください。',
		'Enter a transparency from 0 to 100 percent.':
			'透明度を 0 から 100 パーセントで入力してください。',
		'Updated {count} layers.': '{count} 個のレイヤーを更新しました。',
		'Updated 1 layer.': '1 個のレイヤーを更新しました。',
	},
	ko: {
		'Layer Properties': '레이어 속성',
		OK: '확인',
		Cancel: '취소',
		Name: '이름',
		Visible: '표시',
		Print: '인쇄',
		Lock: '잠금',
		Color: '색',
		'Transparency (%)': '투명도 (%)',
		Layer: '레이어',
		'{page} (background)': '{page} (배경)',
		'{layer}: {flag}': '{layer}: {flag}',
		'{layer}: Color, {color}': '{layer}: 색, {color}',
		'{layer}: Transparency (%)': '{layer}: 투명도 (%)',
		'No Color': '색 없음',
		'More Colors...': '다른 색...',
		'This drawing is read-only: Visible changes how it is shown here and is not saved.':
			'이 그리기는 읽기 전용입니다. [표시]는 여기에서 보이는 방식만 바꾸며 저장되지 않습니다.',
		'This page has no layers. Use Assign to Layer to add one.':
			'이 페이지에는 레이어가 없습니다. [레이어에 할당]을 사용하여 추가하세요.',
		'Enter a transparency from 0 to 100 percent.': '투명도를 0에서 100퍼센트 사이로 입력하세요.',
		'Updated {count} layers.': '레이어 {count}개를 업데이트했습니다.',
		'Updated 1 layer.': '레이어 1개를 업데이트했습니다.',
	},
	'zh-CN': {
		'Layer Properties': '图层属性',
		OK: '确定',
		Cancel: '取消',
		Name: '名称',
		Visible: '可见',
		Print: '打印',
		Lock: '锁定',
		Color: '颜色',
		'Transparency (%)': '透明度 (%)',
		Layer: '图层',
		'{page} (background)': '{page} (背景)',
		'{layer}: {flag}': '{layer}: {flag}',
		'{layer}: Color, {color}': '{layer}: 颜色，{color}',
		'{layer}: Transparency (%)': '{layer}: 透明度 (%)',
		'No Color': '无颜色',
		'More Colors...': '其他颜色...',
		'This drawing is read-only: Visible changes how it is shown here and is not saved.':
			'此绘图为只读: “可见”只改变此处的显示方式，不会保存。',
		'This page has no layers. Use Assign to Layer to add one.':
			'此页没有图层。请使用“分配层”添加图层。',
		'Enter a transparency from 0 to 100 percent.': '请输入 0 到 100 之间的透明度百分比。',
		'Updated {count} layers.': '已更新 {count} 个图层。',
		'Updated 1 layer.': '已更新 1 个图层。',
	},
};

export const layerText =
	(locale: VisioLocale): LayerTranslate =>
	(text, values = {}) =>
		interpolate((locale === 'en' ? undefined : LAYER_STRINGS[locale][text]) ?? text, values);
