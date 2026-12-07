import { optionStrings } from 'ooxml-core/i18n';
import { deTrust, enTrust, esTrust, frTrust, zhTrust } from './trust';

/** File > Options: the shared Office option strings plus the Display and Proofing panes of Word. */
export const enOptions = {
	...optionStrings.en,
	...enTrust,
	'Choose how Word reads CSV recipient lists for mail merge.':
		'Choose how Word reads CSV recipient lists for mail merge.',
	'Mail Merge': 'Mail Merge',
	'CSV field separator': 'CSV field separator',
	Comma: 'Comma',
	Semicolon: 'Semicolon',
	Tab: 'Tab',
	'Change how document content is displayed on the screen.':
		'Change how document content is displayed on the screen.',
	'Page display options': 'Page display options',
	'Formatting marks': 'Formatting marks',
	'Check spelling as you type': 'Check spelling as you type',
	'Show document content': 'Show document content',
	'Show bookmarks': 'Show bookmarks',
	'Printing options': 'Printing options',
	'Update fields before printing': 'Update fields before printing',
};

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
	'Check spelling as you type': 'Vérifier l’orthographe au cours de la frappe',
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
	'Check spelling as you type': 'Rechtschreibung während der Eingabe überprüfen',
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
	'Check spelling as you type': 'Revisar la ortografía mientras escribe',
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
	'Check spelling as you type': '键入时检查拼写',
	'Show document content': '显示文档内容',
	'Show bookmarks': '显示书签',
	'Printing options': '打印选项',
	'Update fields before printing': '打印前更新域',
};
