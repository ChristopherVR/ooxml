import { optionStrings } from 'ooxml-core/i18n';
import { jaOptionStrings, koOptionStrings } from 'ooxml-core/i18n/japanese-korean';
import type { enOptions } from './en-options';
import { deTrust, esTrust, frTrust, zhTrust, jaTrust, koTrust } from './trust';

export const frOptions: typeof enOptions = {
	...optionStrings.fr,
	...frTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'Choisissez comment Word lit les listes de destinataires CSV pour le publipostage.',
	'Mail Merge': 'Publipostage',
	'CSV field separator': 'Séparateur de champs CSV',
	Comma: 'Virgule',
	Semicolon: 'Point-virgule',
	Tab: 'Tabulation',
	'Change how document content is displayed on the screen.':
		'Modifiez l’affichage du contenu du document à l’écran.',
	'Page display options': 'Options d’affichage des pages',
	'Formatting marks': 'Marques de mise en forme',
	'Show document content': 'Afficher le contenu du document',
	'Show bookmarks': 'Afficher les signets',
	'Printing options': 'Options d’impression',
	'Update fields before printing': 'Mettre à jour les champs avant l’impression',
};

export const deOptions: typeof enOptions = {
	...optionStrings.de,
	...deTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'Legen Sie fest, wie Word CSV-Empfängerlisten für den Seriendruck liest.',
	'Mail Merge': 'Seriendruck',
	'CSV field separator': 'CSV-Feldtrennzeichen',
	Comma: 'Komma',
	Semicolon: 'Semikolon',
	Tab: 'Tabulator',
	'Change how document content is displayed on the screen.':
		'Ändern Sie, wie der Dokumentinhalt auf dem Bildschirm angezeigt wird.',
	'Page display options': 'Seitenanzeigeoptionen',
	'Formatting marks': 'Formatierungszeichen',
	'Show document content': 'Dokumentinhalt anzeigen',
	'Show bookmarks': 'Textmarken anzeigen',
	'Printing options': 'Druckoptionen',
	'Update fields before printing': 'Felder vor dem Drucken aktualisieren',
};

export const esOptions: typeof enOptions = {
	...optionStrings.es,
	...esTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'Elige cómo lee Word las listas de destinatarios CSV para la combinación de correspondencia.',
	'Mail Merge': 'Combinación de correspondencia',
	'CSV field separator': 'Separador de campos CSV',
	Comma: 'Coma',
	Semicolon: 'Punto y coma',
	Tab: 'Tabulación',
	'Change how document content is displayed on the screen.':
		'Cambie la forma en que se muestra el contenido del documento en pantalla.',
	'Page display options': 'Opciones de presentación de página',
	'Formatting marks': 'Marcas de formato',
	'Show document content': 'Mostrar contenido de documento',
	'Show bookmarks': 'Mostrar marcadores',
	'Printing options': 'Opciones de impresión',
	'Update fields before printing': 'Actualizar campos antes de imprimir',
};

export const zhOptions: typeof enOptions = {
	...optionStrings['zh-CN'],
	...zhTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'选择 Word 读取邮件合并 CSV 收件人列表的方式。',
	'Mail Merge': '邮件合并',
	'CSV field separator': 'CSV 字段分隔符',
	Comma: '逗号',
	Semicolon: '分号',
	Tab: '制表符',
	'Change how document content is displayed on the screen.': '更改文档内容在屏幕上的显示方式。',
	'Page display options': '页面显示选项',
	'Formatting marks': '格式标记',
	'Show document content': '显示文档内容',
	'Show bookmarks': '显示书签',
	'Printing options': '打印选项',
	'Update fields before printing': '打印前更新域',
};

export const jaOptions: typeof enOptions = {
	...jaOptionStrings,
	...jaTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'差し込み印刷の CSV 宛先リストを Word が読み取る方法を選択します。',
	'Mail Merge': '差し込み印刷',
	'CSV field separator': 'CSV のフィールド区切り記号',
	Comma: 'コンマ',
	Semicolon: 'セミコロン',
	Tab: 'タブ',
	'Change how document content is displayed on the screen.':
		'文書の内容を画面に表示する方法を変更します。',
	'Page display options': 'ページ表示オプション',
	'Formatting marks': '編集記号',
	'Show document content': '文書の内容の表示',
	'Show bookmarks': 'ブックマークを表示する',
	'Printing options': '印刷オプション',
	'Update fields before printing': '印刷する前にフィールドを更新する',
};

export const koOptions: typeof enOptions = {
	...koOptionStrings,
	...koTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'Word에서 편지 병합의 CSV 받는 사람 목록을 읽는 방법을 선택합니다.',
	'Mail Merge': '편지 병합',
	'CSV field separator': 'CSV 필드 구분 기호',
	Comma: '쉼표',
	Semicolon: '세미콜론',
	Tab: '탭',
	'Change how document content is displayed on the screen.':
		'화면에 문서 내용이 표시되는 방식을 변경합니다.',
	'Page display options': '페이지 표시 옵션',
	'Formatting marks': '서식 기호',
	'Show document content': '문서 내용 표시',
	'Show bookmarks': '책갈피 표시',
	'Printing options': '인쇄 옵션',
	'Update fields before printing': '인쇄 전에 필드 업데이트',
};
