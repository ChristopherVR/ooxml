import type { enObjects } from './en-objects';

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

export const jaObjects: ObjectStrings = {
	'Content control': 'コンテンツ コントロール',
	'Rich text': 'リッチ テキスト',
	'Plain text': 'テキスト',
	'Check box': 'チェック ボックス',
	'Drop-down list': 'ドロップダウン リスト',
	'Combo box': 'コンボ ボックス',
	'Date picker': '日付選択',
	'Properties…': 'プロパティ…',
	'Repeating section': '繰り返しセクション',
	Picture: '図',
	Item: '項目',
	'Insert {item} Before': '前に {item} を挿入',
	'Insert {item} After': '後に {item} を挿入',
	'Delete {item}': '{item} を削除',
	'Choose Picture…': '図の選択…',
	'Building block gallery': '文書パーツ ギャラリー',
	'Choose Building Block…': '文書パーツの選択…',
	'A content control cannot be inserted here.': 'ここにはコンテンツ コントロールを挿入できません。',
	'This gallery has no building blocks. Add some with Insert > Quick Parts.':
		'このギャラリーには文書パーツがありません。[挿入] > [クイック パーツ] で追加してください。',
	'A building block of several paragraphs needs a content control that fills its paragraph.':
		'複数の段落を含む文書パーツには、段落全体を占めるコンテンツ コントロールが必要です。',
	'Turn off Track Changes to insert this building block.':
		'この文書パーツを挿入するには、変更履歴の記録をオフにしてください。',
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.':
		'文書パーツの一部 (リスト、リンクされた図、オブジェクト、コメントなど) は挿入されませんでした。',
	'The section does not allow items to be added or deleted.':
		'このセクションでは、項目の追加や削除はできません。',
	'A locked content control does not allow this.':
		'ロックされたコンテンツ コントロールでは、この操作は実行できません。',
	'A repeating section keeps at least one item.':
		'繰り返しセクションには、少なくとも 1 つの項目が残ります。',
	'A merged cell runs past these rows.': '結合されたセルがこれらの行の外まで及んでいます。',
	'The table in the same cell does not allow this.':
		'同じセル内の表では、この操作は実行できません。',
	'The rows of this table cannot be changed.': 'この表の行は変更できません。',
	'The item holds a drawing that cannot be copied.':
		'この項目には、コピーできない図形が含まれています。',
	'The data bound to this section cannot be kept in step.':
		'このセクションにバインドされたデータの同期を保つことができません。',
	'Track Changes does not record added or deleted items.':
		'追加または削除した項目は、変更履歴に記録されません。',
	'Turn off Track Changes to add or delete items.':
		'項目を追加または削除するには、変更履歴の記録をオフにしてください。',
	'Select whole paragraphs or rows of one story.':
		'同じ文章内の段落全体または行全体を選択してください。',
	'Turn off Track Changes to insert this control.':
		'このコントロールを挿入するには、変更履歴の記録をオフにしてください。',
	'Content control properties': 'コンテンツ コントロールのプロパティ',
	Tag: 'タグ',
	'Content control cannot be deleted': 'コンテンツ コントロールは削除できません',
	'Contents cannot be edited': '内容は編集できません',
	'Drop-down list entries (one per line)': 'ドロップダウン リストの項目 (1 行に 1 つ)',
	'Date display format': '日付の表示形式',
	'Select a content control to edit its properties.':
		'プロパティを編集するコンテンツ コントロールを選択してください。',
	'Previous month': '前の月',
	'Next month': '来月',
	Today: '今日',
	'Insert or Edit Equation…': '数式の挿入または編集…',
	'Area of Circle': '円の面積',
	'Quadratic Formula': '二次方程式の解の公式',
	'Pythagorean Theorem': 'ピタゴラスの定理',
	'Binomial Theorem': '二項定理',
	'LaTeX equation': 'LaTeX 数式',
	'Display equation on its own line': '数式を独立した行に表示する',
	'Type a LaTeX equation to see a preview.': 'LaTeX 数式を入力すると、プレビューが表示されます。',
	'This LaTeX could not be converted to an equation.': 'この LaTeX は数式に変換できませんでした。',
};

export const koObjects: ObjectStrings = {
	'Content control': '콘텐츠 컨트롤',
	'Rich text': '서식 있는 텍스트',
	'Plain text': '일반 텍스트',
	'Check box': '확인란',
	'Drop-down list': '드롭다운 목록',
	'Combo box': '콤보 상자',
	'Date picker': '날짜 선택',
	'Properties…': '속성…',
	'Repeating section': '반복 구역',
	Picture: '그림',
	Item: '항목',
	'Insert {item} Before': '앞에 {item} 삽입',
	'Insert {item} After': '뒤에 {item} 삽입',
	'Delete {item}': '{item} 삭제',
	'Choose Picture…': '그림 선택…',
	'Building block gallery': '문서 블록 갤러리',
	'Choose Building Block…': '문서 블록 선택…',
	'A content control cannot be inserted here.': '여기에는 콘텐츠 컨트롤을 삽입할 수 없습니다.',
	'This gallery has no building blocks. Add some with Insert > Quick Parts.':
		'이 갤러리에는 문서 블록이 없습니다. 삽입 > 빠른 문서 요소에서 추가하세요.',
	'A building block of several paragraphs needs a content control that fills its paragraph.':
		'여러 단락으로 된 문서 블록에는 단락을 채우는 콘텐츠 컨트롤이 필요합니다.',
	'Turn off Track Changes to insert this building block.':
		'이 문서 블록을 삽입하려면 변경 내용 추적을 끄세요.',
	'Part of the building block was left out, such as a list, a linked picture, an object or a comment.':
		'목록, 연결된 그림, 개체, 메모 등 문서 블록의 일부가 생략되었습니다.',
	'The section does not allow items to be added or deleted.':
		'이 구역에서는 항목을 추가하거나 삭제할 수 없습니다.',
	'A locked content control does not allow this.':
		'잠긴 콘텐츠 컨트롤에서는 이 작업을 할 수 없습니다.',
	'A repeating section keeps at least one item.':
		'반복 구역에는 항목이 하나 이상 남아 있어야 합니다.',
	'A merged cell runs past these rows.': '병합된 셀이 이 행들을 벗어나 걸쳐 있습니다.',
	'The table in the same cell does not allow this.':
		'같은 셀에 있는 표에서는 이 작업을 할 수 없습니다.',
	'The rows of this table cannot be changed.': '이 표의 행은 변경할 수 없습니다.',
	'The item holds a drawing that cannot be copied.':
		'이 항목에는 복사할 수 없는 그리기 개체가 있습니다.',
	'The data bound to this section cannot be kept in step.':
		'이 구역에 바인딩된 데이터를 일치하게 유지할 수 없습니다.',
	'Track Changes does not record added or deleted items.':
		'변경 내용 추적에서는 추가하거나 삭제한 항목을 기록하지 않습니다.',
	'Turn off Track Changes to add or delete items.':
		'항목을 추가하거나 삭제하려면 변경 내용 추적을 끄세요.',
	'Select whole paragraphs or rows of one story.': '한 본문 영역의 전체 단락 또는 행을 선택하세요.',
	'Turn off Track Changes to insert this control.':
		'이 컨트롤을 삽입하려면 변경 내용 추적을 끄세요.',
	'Content control properties': '콘텐츠 컨트롤 속성',
	Tag: '태그',
	'Content control cannot be deleted': '콘텐츠 컨트롤을 삭제할 수 없음',
	'Contents cannot be edited': '내용을 편집할 수 없음',
	'Drop-down list entries (one per line)': '드롭다운 목록 항목(한 줄에 하나)',
	'Date display format': '날짜 표시 형식',
	'Select a content control to edit its properties.': '속성을 편집할 콘텐츠 컨트롤을 선택하세요.',
	'Previous month': '이전 달',
	'Next month': '다음 달',
	Today: '오늘',
	'Insert or Edit Equation…': '수식 삽입 또는 편집…',
	'Area of Circle': '원의 넓이',
	'Quadratic Formula': '근의 공식',
	'Pythagorean Theorem': '피타고라스 정리',
	'Binomial Theorem': '이항 정리',
	'LaTeX equation': 'LaTeX 수식',
	'Display equation on its own line': '수식을 별도의 줄에 표시',
	'Type a LaTeX equation to see a preview.': '미리 보려면 LaTeX 수식을 입력하세요.',
	'This LaTeX could not be converted to an equation.': '이 LaTeX를 수식으로 변환할 수 없습니다.',
};
