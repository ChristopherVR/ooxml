/** The text of Customize Ribbon in every language the products have. */
import { interpolate, normalizeLocale } from 'ooxml-core/i18n';

const LOCALES = ['fr', 'de', 'es', 'zh-CN', 'ja', 'ko'] as const;

type Translations = readonly [string, string, string, string, string, string];

export const CUSTOMIZE_STRINGS = {
	'Choose the tabs, groups and commands the ribbon shows, and their order.': [
		'Choisissez les onglets, groupes et commandes affichés par le ruban, ainsi que leur ordre.',
		'Wählen Sie die Registerkarten, Gruppen und Befehle des Menübands und ihre Reihenfolge aus.',
		'Elija las pestañas, los grupos y los comandos que muestra la cinta y su orden.',
		'选择功能区显示的选项卡、组和命令及其顺序。',
		'リボンに表示するタブ、グループ、コマンドとその順序を選択します。',
		'리본에 표시할 탭, 그룹, 명령과 순서를 선택합니다.',
	],
	'Choose the tabs the ribbon shows, their names and their order.': [
		'Choisissez les onglets affichés par le ruban, leur nom et leur ordre.',
		'Wählen Sie die Registerkarten des Menübands, ihre Namen und ihre Reihenfolge aus.',
		'Elija las pestañas que muestra la cinta, sus nombres y su orden.',
		'选择功能区显示的选项卡、其名称和顺序。',
		'リボンに表示するタブとその名前、順序を選択します。',
		'리본에 표시할 탭, 이름, 순서를 선택합니다.',
	],
	'New Tab': [
		'Nouvel onglet',
		'Neue Registerkarte',
		'Nueva pestaña',
		'新建选项卡',
		'新しいタブ',
		'새 탭',
	],
	'New Group': [
		'Nouveau groupe',
		'Neue Gruppe',
		'Nuevo grupo',
		'新建组',
		'新しいグループ',
		'새 그룹',
	],
	'New Group in {name}': [
		'Nouveau groupe dans {name}',
		'Neue Gruppe in {name}',
		'Nuevo grupo en {name}',
		'在“{name}”中新建组',
		'{name} に新しいグループ',
		'{name}에 새 그룹',
	],
	'Import layout': [
		'Importer la disposition',
		'Layout importieren',
		'Importar diseño',
		'导入布局',
		'レイアウトのインポート',
		'레이아웃 가져오기',
	],
	'Export layout': [
		'Exporter la disposition',
		'Layout exportieren',
		'Exportar diseño',
		'导出布局',
		'レイアウトのエクスポート',
		'레이아웃 내보내기',
	],
	'Reset all customizations': [
		'Réinitialiser toutes les personnalisations',
		'Alle Anpassungen zurücksetzen',
		'Restablecer todas las personalizaciones',
		'重置所有自定义项',
		'すべてのユーザー設定をリセット',
		'모든 사용자 지정 다시 설정',
	],
	'Move {name} up': [
		'Monter {name}',
		'{name} nach oben',
		'Subir {name}',
		'上移 {name}',
		'{name} を上へ移動',
		'{name} 위로 이동',
	],
	'Move {name} down': [
		'Descendre {name}',
		'{name} nach unten',
		'Bajar {name}',
		'下移 {name}',
		'{name} を下へ移動',
		'{name} 아래로 이동',
	],
	'Rename {name}': [
		'Renommer {name}',
		'{name} umbenennen',
		'Cambiar el nombre de {name}',
		'重命名 {name}',
		'{name} の名前を変更',
		'{name} 이름 바꾸기',
	],
	'New name of {name}': [
		'Nouveau nom de {name}',
		'Neuer Name von {name}',
		'Nuevo nombre de {name}',
		'{name} 的新名称',
		'{name} の新しい名前',
		'{name}의 새 이름',
	],
	'Remove {name}': [
		'Supprimer {name}',
		'{name} entfernen',
		'Quitar {name}',
		'删除 {name}',
		'{name} を削除',
		'{name} 제거',
	],
	'Tab of {name}': [
		'Onglet de {name}',
		'Registerkarte von {name}',
		'Pestaña de {name}',
		'{name} 所在的选项卡',
		'{name} のタブ',
		'{name}의 탭',
	],
	'Add a command to {name}': [
		'Ajouter une commande à {name}',
		'Befehl zu {name} hinzufügen',
		'Agregar un comando a {name}',
		'向 {name} 添加命令',
		'{name} にコマンドを追加',
		'{name}에 명령 추가',
	],
	'Add a command': [
		'Ajouter une commande',
		'Befehl hinzufügen',
		'Agregar un comando',
		'添加命令',
		'コマンドの追加',
		'명령 추가',
	],
	'Shown for a matching selection': [
		'Affiché pour une sélection correspondante',
		'Wird bei passender Auswahl angezeigt',
		'Se muestra con una selección adecuada',
		'选中相应内容时显示',
		'対応する選択時に表示',
		'해당 항목 선택 시 표시',
	],
	'The file is not a ribbon layout, so nothing changed.': [
		'Le fichier n’est pas une disposition de ruban ; rien n’a été modifié.',
		'Die Datei ist kein Menübandlayout. Es wurde nichts geändert.',
		'El archivo no es un diseño de cinta; no se ha cambiado nada.',
		'该文件不是功能区布局，未作任何更改。',
		'ファイルはリボン レイアウトではないため、何も変更されていません。',
		'파일이 리본 레이아웃이 아니므로 변경된 내용이 없습니다.',
	],
	'The layout was exported by another app, so nothing changed.': [
		'La disposition provient d’une autre application ; rien n’a été modifié.',
		'Das Layout stammt aus einer anderen App. Es wurde nichts geändert.',
		'El diseño procede de otra aplicación; no se ha cambiado nada.',
		'该布局由其他应用导出，未作任何更改。',
		'レイアウトは別のアプリのものであるため、何も変更されていません。',
		'다른 앱에서 내보낸 레이아웃이므로 변경된 내용이 없습니다.',
	],
	'The layout was imported.': [
		'La disposition a été importée.',
		'Das Layout wurde importiert.',
		'Se ha importado el diseño.',
		'已导入布局。',
		'レイアウトをインポートしました。',
		'레이아웃을 가져왔습니다.',
	],
} as const satisfies Record<string, Translations>;

export type CustomizeText = (text: keyof typeof CUSTOMIZE_STRINGS, name?: string) => string;

export function customizeText(locale: string): CustomizeText {
	const index = LOCALES.findIndex((code) => code === normalizeLocale(locale, LOCALES, 'en'));
	return (text, name = '') => interpolate(CUSTOMIZE_STRINGS[text][index] ?? text, { name });
}
