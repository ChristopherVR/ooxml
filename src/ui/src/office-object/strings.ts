import { interpolate, normalizeOfficeLocale, type OfficeLocale } from 'ooxml-core/i18n';

const LANGUAGES: readonly OfficeLocale[] = ['en', 'fr', 'de', 'es', 'zh-CN', 'ja', 'ko'];

type Row = readonly [
	en: string,
	fr: string,
	de: string,
	es: string,
	zhCn: string,
	ja: string,
	ko: string,
];

/** The texts of the Object dialog and of an object being edited, shared by the three editors. */
const TEXT = {
	'Insert Object': [
		'Insert Object',
		'Insérer un objet',
		'Objekt einfügen',
		'Insertar objeto',
		'插入对象',
		'オブジェクトの挿入',
		'개체 삽입',
	],
	'This object is only on this device. Collaborators do not see it.': [
		'This object is only on this device. Collaborators do not see it.',
		'Cet objet se trouve uniquement sur cet appareil. Les collaborateurs ne le voient pas.',
		'Dieses Objekt ist nur auf diesem Gerät. Mitwirkende sehen es nicht.',
		'Este objeto solo está en este dispositivo. Los colaboradores no lo ven.',
		'此对象仅保存在此设备上。协作者看不到它。',
		'このオブジェクトはこのデバイスにのみ存在します。共同編集者には表示されません。',
		'이 개체는 이 장치에만 있습니다. 공동 작업자에게는 표시되지 않습니다.',
	],
	'Create New': [
		'Create New',
		'Créer',
		'Neu erstellen',
		'Crear nuevo',
		'新建',
		'新規作成',
		'새로 만들기',
	],
	'Create from File': [
		'Create from File',
		'Créer à partir du fichier',
		'Aus Datei erstellen',
		'Crear desde un archivo',
		'由文件创建',
		'ファイルから',
		'파일로부터 만들기',
	],
	'Object type': [
		'Object type',
		"Type d'objet",
		'Objekttyp',
		'Tipo de objeto',
		'对象类型',
		'オブジェクトの種類',
		'개체 유형',
	],
	'Display as icon': [
		'Display as icon',
		"Afficher sous forme d'icône",
		'Als Symbol anzeigen',
		'Mostrar como icono',
		'显示为图标',
		'アイコンで表示',
		'아이콘으로 표시',
	],
	'The object shows its content in this file.': [
		'The object shows its content in this file.',
		"L'objet affiche son contenu dans ce fichier.",
		'Das Objekt zeigt seinen Inhalt in dieser Datei.',
		'El objeto muestra su contenido en este archivo.',
		'该对象在此文件中显示其内容。',
		'オブジェクトの内容がこのファイルに表示されます。',
		'개체의 내용이 이 파일에 표시됩니다.',
	],
	'The object shows as an icon with its name.': [
		'The object shows as an icon with its name.',
		"L'objet s'affiche sous forme d'icône avec son nom.",
		'Das Objekt wird als Symbol mit seinem Namen angezeigt.',
		'El objeto se muestra como un icono con su nombre.',
		'该对象显示为带有名称的图标。',
		'オブジェクトは名前の付いたアイコンで表示されます。',
		'개체가 이름이 있는 아이콘으로 표시됩니다.',
	],
	'Browse...': [
		'Browse...',
		'Parcourir...',
		'Durchsuchen...',
		'Examinar...',
		'浏览...',
		'参照...',
		'찾아보기...',
	],
	Close: ['Close', 'Fermer', 'Schließen', 'Cerrar', '关闭', '閉じる', '닫기'],
	Cancel: ['Cancel', 'Annuler', 'Abbrechen', 'Cancelar', '取消', 'キャンセル', '취소'],
	Insert: ['Insert', 'Insérer', 'Einfügen', 'Insertar', '插入', '挿入', '삽입'],
	docx: [
		'Word Document',
		'Document Word',
		'Word-Dokument',
		'Documento de Word',
		'Word 文档',
		'Word 文書',
		'Word 문서',
	],
	xlsx: [
		'Excel Worksheet',
		'Feuille de calcul Excel',
		'Excel-Arbeitsblatt',
		'Hoja de cálculo de Excel',
		'Excel 工作表',
		'Excel ワークシート',
		'Excel 워크시트',
	],
	pptx: [
		'PowerPoint Presentation',
		'Présentation PowerPoint',
		'PowerPoint-Präsentation',
		'Presentación de PowerPoint',
		'PowerPoint 演示文稿',
		'PowerPoint プレゼンテーション',
		'PowerPoint 프레젠테이션',
	],
	vsdx: [
		'Visio Drawing',
		'Dessin Visio',
		'Visio-Zeichnung',
		'Dibujo de Visio',
		'Visio 绘图',
		'Visio 図面',
		'Visio 드로잉',
	],
	'Choose a valid Word, Excel, PowerPoint or Visio file without macros, up to 32 MB.': [
		'Choose a valid Word, Excel, PowerPoint or Visio file without macros, up to 32 MB.',
		'Choisissez un fichier Word, Excel, PowerPoint ou Visio valide sans macros, de 32 Mo maximum.',
		'Wählen Sie eine gültige Word-, Excel-, PowerPoint- oder Visio-Datei ohne Makros mit höchstens 32 MB aus.',
		'Elija un archivo válido de Word, Excel, PowerPoint o Visio sin macros, de hasta 32 MB.',
		'请选择不含宏且不超过 32 MB 的有效 Word、Excel、PowerPoint 或 Visio 文件。',
		'マクロを含まない 32 MB 以下の有効な Word、Excel、PowerPoint、または Visio ファイルを選択してください。',
		'매크로가 없는 32MB 이하의 올바른 Word, Excel, PowerPoint 또는 Visio 파일을 선택하세요.',
	],
	'The object could not be created. Try again.': [
		'The object could not be created. Try again.',
		"L'objet n'a pas pu être créé. Réessayez.",
		'Das Objekt konnte nicht erstellt werden. Versuchen Sie es noch einmal.',
		'No se pudo crear el objeto. Inténtelo de nuevo.',
		'无法创建该对象。请重试。',
		'オブジェクトを作成できませんでした。もう一度お試しください。',
		'개체를 만들 수 없습니다. 다시 시도하세요.',
	],
	'No editor for this object': [
		'No editor for this object',
		'Aucun éditeur pour cet objet',
		'Kein Editor für dieses Objekt',
		'No hay ningún editor para este objeto',
		'没有可用于此对象的编辑器',
		'このオブジェクトを編集できるアプリがありません',
		'이 개체를 편집할 수 있는 앱이 없습니다',
	],
	'This page cannot edit "{name}" ({type}). You can save a copy and open it in another app. The object in this file stays as it is.':
		[
			'This page cannot edit "{name}" ({type}). You can save a copy and open it in another app. The object in this file stays as it is.',
			"Cette page ne peut pas modifier « {name} » ({type}). Vous pouvez enregistrer une copie et l'ouvrir dans une autre application. L'objet de ce fichier reste inchangé.",
			'Auf dieser Seite kann „{name}“ ({type}) nicht bearbeitet werden. Sie können eine Kopie speichern und in einer anderen App öffnen. Das Objekt in dieser Datei bleibt unverändert.',
			'Esta página no puede editar «{name}» ({type}). Puede guardar una copia y abrirla en otra aplicación. El objeto de este archivo no cambia.',
			'此页面无法编辑“{name}”（{type}）。你可以保存一个副本，然后在其他应用中打开。此文件中的对象保持不变。',
			'このページでは "{name}" ({type}) を編集できません。コピーを保存して、別のアプリで開くことができます。このファイル内のオブジェクトは変更されません。',
			'이 페이지에서는 "{name}"({type})을(를) 편집할 수 없습니다. 복사본을 저장하여 다른 앱에서 열 수 있습니다. 이 파일의 개체는 그대로 유지됩니다.',
		],
	'To change only its text, use "{command}" in the side pane.': [
		'To change only its text, use "{command}" in the side pane.',
		'Pour modifier seulement son texte, utilisez « {command} » dans le volet latéral.',
		'Um nur den Text zu ändern, verwenden Sie „{command}“ im Seitenbereich.',
		'Para cambiar solo el texto, use «{command}» en el panel lateral.',
		'若只需更改其文本，请使用侧边窗格中的“{command}”。',
		'テキストだけを変更するには、サイド ウィンドウの "{command}" を使用してください。',
		'텍스트만 변경하려면 측면 창의 "{command}"을(를) 사용하세요.',
	],
	'Save a Copy': [
		'Save a Copy',
		'Enregistrer une copie',
		'Kopie speichern',
		'Guardar una copia',
		'保存副本',
		'コピーを保存',
		'복사본 저장',
	],
	'The object could not be opened. Its file has macros, is damaged or too large, or has no editor here.':
		[
			'The object could not be opened. Its file has macros, is damaged or too large, or has no editor here.',
			"L'objet n'a pas pu être ouvert. Son fichier contient des macros, est endommagé ou trop volumineux, ou n'a pas d'éditeur ici.",
			'Das Objekt konnte nicht geöffnet werden. Seine Datei enthält Makros, ist beschädigt oder zu groß oder hat hier keinen Editor.',
			'No se pudo abrir el objeto. Su archivo contiene macros, está dañado, es demasiado grande o no tiene un editor aquí.',
			'无法打开该对象。其文件包含宏、已损坏、过大，或此处没有可用的编辑器。',
			'オブジェクトを開けませんでした。ファイルにマクロが含まれている、破損している、大きすぎる、またはここで使えるエディターがありません。',
			'개체를 열 수 없습니다. 파일에 매크로가 있거나, 손상되었거나, 너무 크거나, 여기에 편집기가 없습니다.',
		],
	'The object could not be stored. Its file has macros, is over 32 MB or is no longer of the same file type. Save a copy to keep your edits.':
		[
			'The object could not be stored. Its file has macros, is over 32 MB or is no longer of the same file type. Save a copy to keep your edits.',
			"L'objet n'a pas pu être enregistré. Son fichier contient des macros, dépasse 32 Mo ou n'est plus du même type. Enregistrez une copie pour conserver vos modifications.",
			'Das Objekt konnte nicht gespeichert werden. Seine Datei enthält Makros, ist größer als 32 MB oder hat nicht mehr denselben Dateityp. Speichern Sie eine Kopie, um Ihre Änderungen zu behalten.',
			'No se pudo guardar el objeto. Su archivo contiene macros, supera los 32 MB o ya no es del mismo tipo. Guarde una copia para conservar los cambios.',
			'无法存储该对象。其文件包含宏、超过 32 MB，或文件类型已改变。请保存副本以保留你的编辑。',
			'オブジェクトを保存できませんでした。ファイルにマクロが含まれている、32 MB を超えている、またはファイルの種類が変わっています。編集内容を残すには、コピーを保存してください。',
			'개체를 저장할 수 없습니다. 파일에 매크로가 있거나, 32MB를 초과하거나, 파일 형식이 달라졌습니다. 편집한 내용을 유지하려면 복사본을 저장하세요.',
		],
	'The object was deleted or changed meanwhile. Save a copy to keep your edits.': [
		'The object was deleted or changed meanwhile. Save a copy to keep your edits.',
		"L'objet a été supprimé ou modifié entre-temps. Enregistrez une copie pour conserver vos modifications.",
		'Das Objekt wurde inzwischen gelöscht oder geändert. Speichern Sie eine Kopie, um Ihre Änderungen zu behalten.',
		'El objeto se eliminó o se modificó mientras tanto. Guarde una copia para conservar los cambios.',
		'该对象在此期间已被删除或更改。请保存副本以保留你的编辑。',
		'オブジェクトはその間に削除または変更されました。編集内容を残すには、コピーを保存してください。',
		'그동안 개체가 삭제되거나 변경되었습니다. 편집한 내용을 유지하려면 복사본을 저장하세요.',
	],
} satisfies Record<string, Row>;

export type ObjectText = keyof typeof TEXT;
export type ObjectTranslate = (key: ObjectText, values?: Record<string, string>) => string;

/** The texts in the editor's display language; an unknown language reads English. */
export function objectText(locale: string | undefined): ObjectTranslate {
	const column = LANGUAGES.indexOf(normalizeOfficeLocale(locale));
	return (key, values) => {
		const row: Row = TEXT[key];
		const text = row[column] ?? row[0];
		return values ? interpolate(text, values) : text;
	};
}
