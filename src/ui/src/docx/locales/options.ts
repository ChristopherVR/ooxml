import { optionStrings } from 'ooxml-core/i18n';
import { deTrust, enTrust, esTrust, frTrust, zhTrust } from './trust';

/** File > Options: the shared Office option strings plus the Display and Proofing panes of Word. */
export const enOptions = {
	...optionStrings.en,
	...enTrust,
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
	'Change how document content is displayed on the screen.': '更改文档内容在屏幕上的显示方式。',
	'Page display options': '页面显示选项',
	'Formatting marks': '格式标记',
	'Check spelling as you type': '键入时检查拼写',
	'Show document content': '显示文档内容',
	'Show bookmarks': '显示书签',
	'Printing options': '打印选项',
	'Update fields before printing': '打印前更新域',
};
