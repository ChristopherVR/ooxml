// Edit Wrap Points, loaded with its overlay. The menu item is with the other Arrange labels.
import type { EditorLocale } from '../localization';

export const wrapPointStrings = {
	point: {
		en: 'Wrap point {index} of {count}',
		fr: 'Point de l’habillage {index} sur {count}',
		de: 'Rahmenpunkt {index} von {count}',
		es: 'Punto de ajuste {index} de {count}',
		'zh-CN': '第 {index} 个环绕顶点，共 {count} 个',
		ja: '折り返し点 {index}/{count}',
		ko: '배치 점 {index}/{count}',
	},
	help: {
		en: 'Arrow keys move the point, Insert adds one after it, Delete removes it and Escape finishes.',
		fr: 'Les touches de direction déplacent le point, Inser en ajoute un après, Suppr le supprime et Échap termine.',
		de: 'Pfeiltasten verschieben den Punkt, Einfg fügt danach einen hinzu, Entf entfernt ihn und Esc beendet die Bearbeitung.',
		es: 'Las teclas de dirección mueven el punto, Insertar agrega otro después, Supr lo elimina y Esc termina.',
		'zh-CN': '使用箭头键移动顶点，按 Insert 在其后添加顶点，按 Delete 删除顶点，按 Esc 完成。',
		ja: '方向キーで点を移動し、Insert キーでその後に点を追加し、Delete キーで削除し、Esc キーで終了します。',
		ko: '화살표 키로 점을 이동하고, Insert 키로 뒤에 점을 추가하고, Delete 키로 삭제하고, Esc 키로 마칩니다.',
	},
} satisfies Record<string, Record<EditorLocale, string>>;
