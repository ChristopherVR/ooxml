/** Content controls, equations and shapes: the Insert menus, their dialogs and the calendar. */
export const enObjects = {
	'Content control': 'Content control',
	'Rich text': 'Rich text',
	'Plain text': 'Plain text',
	'Check box': 'Check box',
	'Drop-down list': 'Drop-down list',
	'Combo box': 'Combo box',
	'Date picker': 'Date picker',
	'Properties…': 'Properties…',
	'Repeating section': 'Repeating section',
	Picture: 'Picture',
	Item: 'Item',
	'Insert {item} Before': 'Insert {item} Before',
	'Insert {item} After': 'Insert {item} After',
	'Delete {item}': 'Delete {item}',
	'Choose Picture…': 'Choose Picture…',
	'Building block gallery': 'Building block gallery',
	'Choose Building Block…': 'Choose Building Block…',
	'A content control cannot be inserted here.': 'A content control cannot be inserted here.',
	'This gallery has no building blocks. Add some with Insert > Quick Parts.':
		'This gallery has no building blocks. Add some with Insert > Quick Parts.',
	'A building block of several paragraphs needs a content control that fills its paragraph.':
		'A building block of several paragraphs needs a content control that fills its paragraph.',
	'Turn off Track Changes to insert this building block.':
		'Turn off Track Changes to insert this building block.',
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.':
		'Part of the building block was left out, such as a list, a linked picture, an object or a comment.',
	'The section does not allow items to be added or deleted.':
		'The section does not allow items to be added or deleted.',
	'A locked content control does not allow this.': 'A locked content control does not allow this.',
	'A repeating section keeps at least one item.': 'A repeating section keeps at least one item.',
	'A merged cell runs past these rows.': 'A merged cell runs past these rows.',
	'The table in the same cell does not allow this.':
		'The table in the same cell does not allow this.',
	'The rows of this table cannot be changed.': 'The rows of this table cannot be changed.',
	'The item holds a drawing that cannot be copied.':
		'The item holds a drawing that cannot be copied.',
	'The data bound to this section cannot be kept in step.':
		'The data bound to this section cannot be kept in step.',
	'Track Changes does not record added or deleted items.':
		'Track Changes does not record added or deleted items.',
	'Turn off Track Changes to add or delete items.':
		'Turn off Track Changes to add or delete items.',
	'Select whole paragraphs or rows of one story.': 'Select whole paragraphs or rows of one story.',
	'Turn off Track Changes to insert this control.':
		'Turn off Track Changes to insert this control.',
	'Content control properties': 'Content control properties',
	Tag: 'Tag',
	'Content control cannot be deleted': 'Content control cannot be deleted',
	'Contents cannot be edited': 'Contents cannot be edited',
	'Drop-down list entries (one per line)': 'Drop-down list entries (one per line)',
	'Date display format': 'Date display format',
	'Select a content control to edit its properties.':
		'Select a content control to edit its properties.',
	'Previous month': 'Previous month',
	'Next month': 'Next month',
	Today: 'Today',
	'Insert or Edit Equation…': 'Insert or Edit Equation…',
	'Area of Circle': 'Area of Circle',
	'Quadratic Formula': 'Quadratic Formula',
	'Pythagorean Theorem': 'Pythagorean Theorem',
	'Binomial Theorem': 'Binomial Theorem',
	'LaTeX equation': 'LaTeX equation',
	'Display equation on its own line': 'Display equation on its own line',
	'Type a LaTeX equation to see a preview.': 'Type a LaTeX equation to see a preview.',
	'This LaTeX could not be converted to an equation.':
		'This LaTeX could not be converted to an equation.',
} as const;

type Keys = keyof typeof enObjects;
export type ObjectStrings = Record<Keys, string>;

export const frObjects: ObjectStrings = {
	'Content control': 'Contrôle de contenu',
	'Rich text': 'Texte enrichi',
	'Plain text': 'Texte brut',
	'Check box': 'Case à cocher',
	'Drop-down list': 'Liste déroulante',
	'Combo box': 'Zone de liste déroulante modifiable',
	'Date picker': 'Sélecteur de date',
	'Properties…': 'Propriétés…',
	'Repeating section': 'Section extensible',
	Picture: 'Image',
	Item: 'Élément',
	'Insert {item} Before': 'Insérer {item} avant',
	'Insert {item} After': 'Insérer {item} après',
	'Delete {item}': 'Supprimer {item}',
	'Choose Picture…': 'Choisir une image…',
	'Building block gallery': 'Galerie de blocs de construction',
	'Choose Building Block…': 'Choisir un bloc de construction…',
	'A content control cannot be inserted here.':
		'Un contrôle de contenu ne peut pas être inséré ici.',
	'This gallery has no building blocks. Add some with Insert > Quick Parts.':
		'Cette galerie ne contient aucun bloc de construction. Ajoutez-en avec Insertion > QuickPart.',
	'A building block of several paragraphs needs a content control that fills its paragraph.':
		'Un bloc de construction de plusieurs paragraphes nécessite un contrôle de contenu qui occupe tout son paragraphe.',
	'Turn off Track Changes to insert this building block.':
		'Désactivez le suivi des modifications pour insérer ce bloc de construction.',
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.':
		'Une partie du bloc de construction n’a pas été insérée, par exemple une liste, une image liée, un objet ou un commentaire.',
	'The section does not allow items to be added or deleted.':
		"La section n'autorise ni l'ajout ni la suppression d'éléments.",
	'A locked content control does not allow this.':
		'Un contrôle de contenu verrouillé ne le permet pas.',
	'A repeating section keeps at least one item.':
		'Une section extensible conserve au moins un élément.',
	'A merged cell runs past these rows.': 'Une cellule fusionnée dépasse ces lignes.',
	'The table in the same cell does not allow this.':
		'Le tableau de la même cellule ne le permet pas.',
	'The rows of this table cannot be changed.':
		'Les lignes de ce tableau ne peuvent pas être modifiées.',
	'The item holds a drawing that cannot be copied.':
		"L'élément contient un dessin qui ne peut pas être copié.",
	'The data bound to this section cannot be kept in step.':
		'Les données liées à cette section ne peuvent pas être synchronisées.',
	'Track Changes does not record added or deleted items.':
		'Le suivi des modifications n’enregistre pas les éléments ajoutés ou supprimés.',
	'Turn off Track Changes to add or delete items.':
		'Désactivez le suivi des modifications pour ajouter ou supprimer des éléments.',
	'Select whole paragraphs or rows of one story.':
		'Sélectionnez des paragraphes ou des lignes entiers au même endroit du document.',
	'Turn off Track Changes to insert this control.':
		'Désactivez le suivi des modifications pour insérer ce contrôle.',
	'Content control properties': 'Propriétés du contrôle de contenu',
	Tag: 'Balise',
	'Content control cannot be deleted': 'Le contrôle de contenu ne peut pas être supprimé',
	'Contents cannot be edited': 'Le contenu ne peut pas être modifié',
	'Drop-down list entries (one per line)': 'Entrées de la liste déroulante (une par ligne)',
	'Date display format': "Format d'affichage de la date",
	'Select a content control to edit its properties.':
		'Sélectionnez un contrôle de contenu pour modifier ses propriétés.',
	'Previous month': 'Mois précédent',
	'Next month': 'Mois suivant',
	Today: "Aujourd'hui",
	'Insert or Edit Equation…': 'Insérer ou modifier une équation…',
	'Area of Circle': "Aire d'un cercle",
	'Quadratic Formula': 'Formule quadratique',
	'Pythagorean Theorem': 'Théorème de Pythagore',
	'Binomial Theorem': 'Formule du binôme',
	'LaTeX equation': 'Équation LaTeX',
	'Display equation on its own line': "Afficher l'équation sur sa propre ligne",
	'Type a LaTeX equation to see a preview.':
		'Saisissez une équation LaTeX pour afficher un aperçu.',
	'This LaTeX could not be converted to an equation.':
		"Ce code LaTeX n'a pas pu être converti en équation.",
};

export const deObjects: ObjectStrings = {
	'Content control': 'Inhaltssteuerelement',
	'Rich text': 'Formatierter Text',
	'Plain text': 'Nur-Text',
	'Check box': 'Kontrollkästchen',
	'Drop-down list': 'Dropdownliste',
	'Combo box': 'Kombinationsfeld',
	'Date picker': 'Datumsauswahl',
	'Properties…': 'Eigenschaften…',
	'Repeating section': 'Wiederholter Abschnitt',
	Picture: 'Bild',
	Item: 'Element',
	'Insert {item} Before': '{item} davor einfügen',
	'Insert {item} After': '{item} danach einfügen',
	'Delete {item}': '{item} löschen',
	'Choose Picture…': 'Bild auswählen…',
	'Building block gallery': 'Textbausteinkatalog',
	'Choose Building Block…': 'Textbaustein auswählen…',
	'A content control cannot be inserted here.':
		'Hier kann kein Inhaltssteuerelement eingefügt werden.',
	'This gallery has no building blocks. Add some with Insert > Quick Parts.':
		'Dieser Katalog enthält keine Textbausteine. Fügen Sie welche über Einfügen > Schnellbausteine hinzu.',
	'A building block of several paragraphs needs a content control that fills its paragraph.':
		'Ein Textbaustein aus mehreren Absätzen benötigt ein Inhaltssteuerelement, das seinen Absatz ausfüllt.',
	'Turn off Track Changes to insert this building block.':
		'Deaktivieren Sie die Änderungsnachverfolgung, um diesen Textbaustein einzufügen.',
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.':
		'Ein Teil des Textbausteins wurde ausgelassen, zum Beispiel eine Liste, ein verknüpftes Bild, ein Objekt oder ein Kommentar.',
	'The section does not allow items to be added or deleted.':
		'In diesem Abschnitt dürfen keine Elemente hinzugefügt oder gelöscht werden.',
	'A locked content control does not allow this.':
		'Ein gesperrtes Inhaltssteuerelement lässt dies nicht zu.',
	'A repeating section keeps at least one item.':
		'Ein wiederholter Abschnitt behält mindestens ein Element.',
	'A merged cell runs past these rows.': 'Eine verbundene Zelle reicht über diese Zeilen hinaus.',
	'The table in the same cell does not allow this.':
		'Die Tabelle in derselben Zelle lässt dies nicht zu.',
	'The rows of this table cannot be changed.':
		'Die Zeilen dieser Tabelle können nicht geändert werden.',
	'The item holds a drawing that cannot be copied.':
		'Das Element enthält eine Zeichnung, die nicht kopiert werden kann.',
	'The data bound to this section cannot be kept in step.':
		'Die an diesen Abschnitt gebundenen Daten können nicht abgeglichen werden.',
	'Track Changes does not record added or deleted items.':
		'„Änderungen nachverfolgen“ zeichnet hinzugefügte oder gelöschte Elemente nicht auf.',
	'Turn off Track Changes to add or delete items.':
		'Deaktivieren Sie „Änderungen nachverfolgen“, um Elemente hinzuzufügen oder zu löschen.',
	'Select whole paragraphs or rows of one story.':
		'Wählen Sie ganze Absätze oder Zeilen an einer Stelle des Dokuments aus.',
	'Turn off Track Changes to insert this control.':
		'Deaktivieren Sie „Änderungen nachverfolgen“, um dieses Steuerelement einzufügen.',
	'Content control properties': 'Eigenschaften des Inhaltssteuerelements',
	Tag: 'Markierung',
	'Content control cannot be deleted': 'Inhaltssteuerelement kann nicht gelöscht werden',
	'Contents cannot be edited': 'Inhalt kann nicht bearbeitet werden',
	'Drop-down list entries (one per line)': 'Einträge der Dropdownliste (einer pro Zeile)',
	'Date display format': 'Anzeigeformat des Datums',
	'Select a content control to edit its properties.':
		'Wählen Sie ein Inhaltssteuerelement aus, um seine Eigenschaften zu bearbeiten.',
	'Previous month': 'Vorheriger Monat',
	'Next month': 'Nächster Monat',
	Today: 'Heute',
	'Insert or Edit Equation…': 'Formel einfügen oder bearbeiten…',
	'Area of Circle': 'Kreisfläche',
	'Quadratic Formula': 'Quadratische Lösungsformel',
	'Pythagorean Theorem': 'Satz des Pythagoras',
	'Binomial Theorem': 'Binomischer Lehrsatz',
	'LaTeX equation': 'LaTeX-Formel',
	'Display equation on its own line': 'Formel in eigener Zeile anzeigen',
	'Type a LaTeX equation to see a preview.':
		'Geben Sie eine LaTeX-Formel ein, um eine Vorschau zu sehen.',
	'This LaTeX could not be converted to an equation.':
		'Dieser LaTeX-Code konnte nicht in eine Formel umgewandelt werden.',
};

export const esObjects: ObjectStrings = {
	'Content control': 'Control de contenido',
	'Rich text': 'Texto enriquecido',
	'Plain text': 'Texto sin formato',
	'Check box': 'Casilla de verificación',
	'Drop-down list': 'Lista desplegable',
	'Combo box': 'Cuadro combinado',
	'Date picker': 'Selector de fecha',
	'Properties…': 'Propiedades…',
	'Repeating section': 'Sección de repetición',
	Picture: 'Imagen',
	Item: 'Elemento',
	'Insert {item} Before': 'Insertar {item} antes',
	'Insert {item} After': 'Insertar {item} después',
	'Delete {item}': 'Eliminar {item}',
	'Choose Picture…': 'Elegir imagen…',
	'Building block gallery': 'Galería de bloques de creación',
	'Choose Building Block…': 'Elegir bloque de creación…',
	'A content control cannot be inserted here.':
		'No se puede insertar un control de contenido aquí.',
	'This gallery has no building blocks. Add some with Insert > Quick Parts.':
		'Esta galería no tiene bloques de creación. Agréguelos con Insertar > Elementos rápidos.',
	'A building block of several paragraphs needs a content control that fills its paragraph.':
		'Un bloque de creación de varios párrafos necesita un control de contenido que ocupe todo su párrafo.',
	'Turn off Track Changes to insert this building block.':
		'Desactive el control de cambios para insertar este bloque de creación.',
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.':
		'Se omitió parte del bloque de creación, como una lista, una imagen vinculada, un objeto o un comentario.',
	'The section does not allow items to be added or deleted.':
		'La sección no permite agregar ni eliminar elementos.',
	'A locked content control does not allow this.':
		'Un control de contenido bloqueado no lo permite.',
	'A repeating section keeps at least one item.':
		'Una sección de repetición conserva al menos un elemento.',
	'A merged cell runs past these rows.': 'Una celda combinada sobrepasa estas filas.',
	'The table in the same cell does not allow this.': 'La tabla de la misma celda no lo permite.',
	'The rows of this table cannot be changed.': 'Las filas de esta tabla no se pueden cambiar.',
	'The item holds a drawing that cannot be copied.':
		'El elemento contiene un dibujo que no se puede copiar.',
	'The data bound to this section cannot be kept in step.':
		'Los datos enlazados a esta sección no se pueden mantener sincronizados.',
	'Track Changes does not record added or deleted items.':
		'Control de cambios no registra los elementos agregados o eliminados.',
	'Turn off Track Changes to add or delete items.':
		'Desactive Control de cambios para agregar o eliminar elementos.',
	'Select whole paragraphs or rows of one story.':
		'Seleccione párrafos o filas completos del mismo lugar del documento.',
	'Turn off Track Changes to insert this control.':
		'Desactive Control de cambios para insertar este control.',
	'Content control properties': 'Propiedades del control de contenido',
	Tag: 'Etiqueta',
	'Content control cannot be deleted': 'No se puede eliminar el control de contenido',
	'Contents cannot be edited': 'No se puede editar el contenido',
	'Drop-down list entries (one per line)': 'Entradas de la lista desplegable (una por línea)',
	'Date display format': 'Formato de presentación de la fecha',
	'Select a content control to edit its properties.':
		'Seleccione un control de contenido para editar sus propiedades.',
	'Previous month': 'Mes anterior',
	'Next month': 'Mes siguiente',
	Today: 'Hoy',
	'Insert or Edit Equation…': 'Insertar o editar ecuación…',
	'Area of Circle': 'Área del círculo',
	'Quadratic Formula': 'Fórmula cuadrática',
	'Pythagorean Theorem': 'Teorema de Pitágoras',
	'Binomial Theorem': 'Teorema del binomio',
	'LaTeX equation': 'Ecuación LaTeX',
	'Display equation on its own line': 'Mostrar la ecuación en su propia línea',
	'Type a LaTeX equation to see a preview.':
		'Escriba una ecuación LaTeX para ver una vista previa.',
	'This LaTeX could not be converted to an equation.':
		'No se pudo convertir este LaTeX en una ecuación.',
};

export const zhObjects: ObjectStrings = {
	'Content control': '内容控件',
	'Rich text': '格式文本',
	'Plain text': '纯文本',
	'Check box': '复选框',
	'Drop-down list': '下拉列表',
	'Combo box': '组合框',
	'Date picker': '日期选取器',
	'Properties…': '属性…',
	'Repeating section': '重复节',
	Picture: '图片',
	Item: '项目',
	'Insert {item} Before': '在前面插入{item}',
	'Insert {item} After': '在后面插入{item}',
	'Delete {item}': '删除{item}',
	'Choose Picture…': '选择图片…',
	'Building block gallery': '构建基块库',
	'Choose Building Block…': '选择构建基块…',
	'A content control cannot be inserted here.': '无法在此处插入内容控件。',
	'This gallery has no building blocks. Add some with Insert > Quick Parts.':
		'此库中没有构建基块。请通过“插入”>“文档部件”添加。',
	'A building block of several paragraphs needs a content control that fills its paragraph.':
		'包含多个段落的构建基块需要一个独占段落的内容控件。',
	'Turn off Track Changes to insert this building block.': '关闭修订以插入此构建基块。',
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.':
		'构建基块的部分内容未插入，例如列表、链接的图片、对象或批注。',
	'The section does not allow items to be added or deleted.': '该节不允许添加或删除项目。',
	'A locked content control does not allow this.': '锁定的内容控件不允许此操作。',
	'A repeating section keeps at least one item.': '重复节至少保留一个项目。',
	'A merged cell runs past these rows.': '合并的单元格超出了这些行。',
	'The table in the same cell does not allow this.': '同一单元格中的表格不允许此操作。',
	'The rows of this table cannot be changed.': '无法更改此表格的行。',
	'The item holds a drawing that cannot be copied.': '该项目包含无法复制的绘图。',
	'The data bound to this section cannot be kept in step.': '无法使绑定到该节的数据保持同步。',
	'Track Changes does not record added or deleted items.': '修订不会记录添加或删除的项目。',
	'Turn off Track Changes to add or delete items.': '请关闭修订以添加或删除项目。',
	'Select whole paragraphs or rows of one story.': '请选择文档同一位置中的完整段落或行。',
	'Turn off Track Changes to insert this control.': '请关闭修订以插入此控件。',
	'Content control properties': '内容控件属性',
	Tag: '标记',
	'Content control cannot be deleted': '无法删除内容控件',
	'Contents cannot be edited': '无法编辑内容',
	'Drop-down list entries (one per line)': '下拉列表条目(每行一项)',
	'Date display format': '日期显示格式',
	'Select a content control to edit its properties.': '请选择内容控件以编辑其属性。',
	'Previous month': '上个月',
	'Next month': '下个月',
	Today: '今天',
	'Insert or Edit Equation…': '插入或编辑公式…',
	'Area of Circle': '圆的面积',
	'Quadratic Formula': '二次公式',
	'Pythagorean Theorem': '勾股定理',
	'Binomial Theorem': '二项式定理',
	'LaTeX equation': 'LaTeX 公式',
	'Display equation on its own line': '公式单独占一行显示',
	'Type a LaTeX equation to see a preview.': '输入 LaTeX 公式以查看预览。',
	'This LaTeX could not be converted to an equation.': '无法将此 LaTeX 转换为公式。',
};
