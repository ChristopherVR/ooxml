import type { VisioLocale } from '../ribbon-locale';

const en = {
	Shapes: 'Shapes',
	'Close Shapes': 'Close Shapes',
	'Open Shapes': 'Open Shapes',
	'Search shapes': 'Search shapes',
	'Search results': 'Search results',
	'No shapes match your search.': 'No shapes match your search.',
	'More Shapes': 'More Shapes',
	'More Shapes: open another stencil.': 'More Shapes: open another stencil.',
	'Quick Shapes': 'Quick Shapes',
	'Quick Shapes: favourite masters of every open stencil.':
		'Quick Shapes: favourite masters of every open stencil.',
	'No Quick Shapes. Right-click a master to add it.':
		'No Quick Shapes. Right-click a master to add it.',
	'Document Stencil': 'Document Stencil',
	'New Stencil': 'New Stencil',
	'Stencil actions': 'Stencil actions',
	'My Shapes': 'My Shapes',
	Undo: 'Undo',
	'No stencil edit to undo.': 'No stencil edit to undo.',
	'Edit Stencil': 'Edit Stencil',
	'Turn on Edit Stencil to change its masters.': 'Turn on Edit Stencil to change its masters.',
	'Save Stencil': 'Save Stencil',
	'Add Selected Shape': 'Add Selected Shape',
	'Rename Master': 'Rename Master',
	'Delete Master': 'Delete Master',
	'Edit Master': 'Edit Master',
	'Add to My Shapes': 'Add to My Shapes',
	'Remove from My Shapes': 'Remove from My Shapes',
	'Select one editable 2D shape in a drawing.': 'Select one editable 2D shape in a drawing.',
	'Open the source drawing to copy this master.': 'Open the source drawing to copy this master.',
	'Select a top-level shape with editable plain text.':
		'Select a top-level shape with editable plain text.',
	'Open Stencil': 'Open Stencil',
	'Open Stencil...': 'Open Stencil...',
	'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.':
		'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.',
	'Basic Shapes': 'Basic Shapes',
	'Basic Flowchart Shapes': 'Basic Flowchart Shapes',
	'Miscellaneous Flowchart Shapes': 'Miscellaneous Flowchart Shapes',
	'Arrow Shapes': 'Arrow Shapes',
	Master: 'Master',
	'Add to Quick Shapes': 'Add to Quick Shapes',
	'Remove from Quick Shapes': 'Remove from Quick Shapes',
	'Showing the first {limit} masters; {omitted} more are not listed.':
		'Showing the first {limit} masters; {omitted} more are not listed.',
	'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.':
		'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.',
	'The master has no shapes to drop.': 'The master has no shapes to drop.',
	'A master that holds an embedded object cannot be dropped.':
		'A master that holds an embedded object cannot be dropped.',
	'{name}: drag onto the page, or press Enter to add it at the centre.':
		'{name}: drag onto the page, or press Enter to add it at the centre.',
};

export const VISIO_SHAPES_STRINGS = {
	en,
	de: {
		Shapes: 'Shapes',
		'Close Shapes': 'Shapes schließen',
		'Open Shapes': 'Shapes öffnen',
		'Search shapes': 'Shapes suchen',
		'Search results': 'Suchergebnisse',
		'No shapes match your search.': 'Keine Shapes entsprechen Ihrer Suche.',
		'More Shapes': 'Weitere Shapes',
		'More Shapes: open another stencil.': 'Weitere Shapes: eine andere Schablone öffnen.',
		'Quick Shapes': 'Quick-Shapes',
		'Quick Shapes: favourite masters of every open stencil.':
			'Quick-Shapes: bevorzugte Master-Shapes aller geöffneten Schablonen.',
		'No Quick Shapes. Right-click a master to add it.':
			'Keine Quick-Shapes. Klicken Sie mit der rechten Maustaste auf ein Master-Shape, um es hinzuzufügen.',
		'Document Stencil': 'Dokumentschablone',
		'New Stencil': 'Neue Schablone',
		'Stencil actions': 'Schablonenaktionen',
		'My Shapes': 'Meine Shapes',
		Undo: 'Rückgängig',
		'No stencil edit to undo.': 'Es gibt keine Schablonenänderung zum Rückgängigmachen.',
		'Edit Stencil': 'Schablone bearbeiten',
		'Turn on Edit Stencil to change its masters.':
			'Aktivieren Sie die Schablonenbearbeitung, um Masterformen zu ändern.',
		'Save Stencil': 'Schablone speichern',
		'Add Selected Shape': 'Ausgewählte Form hinzufügen',
		'Rename Master': 'Masterform umbenennen',
		'Delete Master': 'Masterform löschen',
		'Edit Master': 'Masterform bearbeiten',
		'Add to My Shapes': 'Zu „Meine Shapes“ hinzufügen',
		'Remove from My Shapes': 'Aus „Meine Shapes“ entfernen',
		'Select one editable 2D shape in a drawing.':
			'Wählen Sie eine bearbeitbare 2D-Form in einer Zeichnung aus.',
		'Open the source drawing to copy this master.':
			'Öffnen Sie zum Kopieren der Masterform die Quellzeichnung.',
		'Select a top-level shape with editable plain text.':
			'Wählen Sie eine Form der obersten Ebene mit bearbeitbarem Klartext.',
		'Open Stencil': 'Schablone öffnen',
		'Open Stencil...': 'Schablone öffnen...',
		'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.':
			'Schablone öffnen: eine .vssx-Schablonendatei. Ältere .vss-Dateien werden nicht unterstützt.',
		'Basic Shapes': 'Standard-Shapes',
		'Basic Flowchart Shapes': 'Standardflussdiagramm-Shapes',
		'Miscellaneous Flowchart Shapes': 'Sonstige Flussdiagramm-Shapes',
		'Arrow Shapes': 'Pfeil-Shapes',
		Master: 'Master-Shape',
		'Add to Quick Shapes': 'Zu Quick-Shapes hinzufügen',
		'Remove from Quick Shapes': 'Aus Quick-Shapes entfernen',
		'Showing the first {limit} masters; {omitted} more are not listed.':
			'Die ersten {limit} Master-Shapes werden angezeigt. {omitted} weitere sind nicht aufgeführt.',
		'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.':
			'Diese Schablonendatei ist hier nicht verfügbar. Die in der Zeichnung verwendeten Shapes befinden sich in der Dokumentschablone.',
		'The master has no shapes to drop.': 'Das Master-Shape enthält keine Shapes zum Ablegen.',
		'A master that holds an embedded object cannot be dropped.':
			'Ein Master-Shape mit einem eingebetteten Objekt kann nicht abgelegt werden.',
		'{name}: drag onto the page, or press Enter to add it at the centre.':
			'{name}: Ziehen Sie das Shape auf das Zeichenblatt, oder drücken Sie die EINGABETASTE, um es mittig hinzuzufügen.',
	},
	es: {
		Shapes: 'Formas',
		'Close Shapes': 'Cerrar Formas',
		'Open Shapes': 'Abrir Formas',
		'Search shapes': 'Buscar formas',
		'Search results': 'Resultados de la búsqueda',
		'No shapes match your search.': 'Ninguna forma coincide con la búsqueda.',
		'More Shapes': 'Más formas',
		'More Shapes: open another stencil.': 'Más formas: abrir otra galería de símbolos.',
		'Quick Shapes': 'Formas rápidas',
		'Quick Shapes: favourite masters of every open stencil.':
			'Formas rápidas: formas maestras favoritas de cada galería abierta.',
		'No Quick Shapes. Right-click a master to add it.':
			'No hay formas rápidas. Haga clic con el botón derecho en una forma maestra para agregarla.',
		'Document Stencil': 'Galería de símbolos del documento',
		'New Stencil': 'Nueva galería de símbolos',
		'Stencil actions': 'Acciones de la galería de símbolos',
		'My Shapes': 'Mis formas',
		Undo: 'Deshacer',
		'No stencil edit to undo.': 'No hay cambios en la plantilla que deshacer.',
		'Edit Stencil': 'Editar plantilla de formas',
		'Turn on Edit Stencil to change its masters.':
			'Active la edición de la plantilla para cambiar sus formas maestras.',
		'Save Stencil': 'Guardar plantilla de formas',
		'Add Selected Shape': 'Agregar forma seleccionada',
		'Rename Master': 'Cambiar nombre de forma maestra',
		'Delete Master': 'Eliminar forma maestra',
		'Edit Master': 'Editar forma maestra',
		'Add to My Shapes': 'Agregar a Mis formas',
		'Remove from My Shapes': 'Quitar de Mis formas',
		'Select one editable 2D shape in a drawing.': 'Seleccione una forma 2D editable en un dibujo.',
		'Open the source drawing to copy this master.':
			'Abra el dibujo de origen para copiar esta forma maestra.',
		'Select a top-level shape with editable plain text.':
			'Seleccione una forma de nivel superior con texto sin formato editable.',
		'Open Stencil': 'Abrir galería de símbolos',
		'Open Stencil...': 'Abrir galería de símbolos...',
		'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.':
			'Abrir galería de símbolos: un archivo .vssx. No se admiten los archivos .vss antiguos.',
		'Basic Shapes': 'Formas básicas',
		'Basic Flowchart Shapes': 'Formas para diagramas de flujo básicos',
		'Miscellaneous Flowchart Shapes': 'Formas varias para diagramas de flujo',
		'Arrow Shapes': 'Formas de flecha',
		Master: 'Forma maestra',
		'Add to Quick Shapes': 'Agregar a Formas rápidas',
		'Remove from Quick Shapes': 'Quitar de Formas rápidas',
		'Showing the first {limit} masters; {omitted} more are not listed.':
			'Se muestran las primeras {limit} formas maestras. Hay {omitted} más que no se muestran.',
		'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.':
			'Este archivo de galería de símbolos no está disponible aquí. Las formas que ya se utilizan en el dibujo están en la galería de símbolos del documento.',
		'The master has no shapes to drop.': 'La forma maestra no contiene formas para colocar.',
		'A master that holds an embedded object cannot be dropped.':
			'No se puede colocar una forma maestra que contiene un objeto incrustado.',
		'{name}: drag onto the page, or press Enter to add it at the centre.':
			'{name}: arrastre la forma a la página o presione Entrar para agregarla en el centro.',
	},
	fr: {
		Shapes: 'Formes',
		'Close Shapes': 'Fermer Formes',
		'Open Shapes': 'Ouvrir Formes',
		'Search shapes': 'Rechercher les formes',
		'Search results': 'Résultats de recherche',
		'No shapes match your search.': 'Aucune forme ne correspond à votre recherche.',
		'More Shapes': 'Autres formes',
		'More Shapes: open another stencil.': 'Autres formes : ouvrir un autre gabarit.',
		'Quick Shapes': 'Formes rapides',
		'Quick Shapes: favourite masters of every open stencil.':
			'Formes rapides : formes maîtres favorites de chaque gabarit ouvert.',
		'No Quick Shapes. Right-click a master to add it.':
			'Aucune forme rapide. Cliquez avec le bouton droit sur une forme maître pour l’ajouter.',
		'Document Stencil': 'Gabarit du document',
		'New Stencil': 'Nouveau gabarit',
		'Stencil actions': 'Actions du gabarit',
		'My Shapes': 'Mes formes',
		Undo: 'Annuler la modification',
		'No stencil edit to undo.': 'Aucune modification du gabarit à annuler.',
		'Edit Stencil': 'Modifier le gabarit',
		'Turn on Edit Stencil to change its masters.':
			'Activez la modification du gabarit pour changer ses formes de base.',
		'Save Stencil': 'Enregistrer le gabarit',
		'Add Selected Shape': 'Ajouter la forme sélectionnée',
		'Rename Master': 'Renommer la forme de base',
		'Delete Master': 'Supprimer la forme de base',
		'Edit Master': 'Modifier la forme de base',
		'Add to My Shapes': 'Ajouter à Mes formes',
		'Remove from My Shapes': 'Retirer de Mes formes',
		'Select one editable 2D shape in a drawing.':
			'Sélectionnez une forme 2D modifiable dans un dessin.',
		'Open the source drawing to copy this master.':
			'Ouvrez le dessin source pour copier cette forme de base.',
		'Select a top-level shape with editable plain text.':
			'Sélectionnez une forme de premier niveau avec du texte brut modifiable.',
		'Open Stencil': 'Ouvrir le gabarit',
		'Open Stencil...': 'Ouvrir le gabarit...',
		'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.':
			'Ouvrir le gabarit : un fichier .vssx. Les anciens fichiers .vss ne sont pas pris en charge.',
		'Basic Shapes': 'Formes de base',
		'Basic Flowchart Shapes': 'Formes de diagramme de flux simple',
		'Miscellaneous Flowchart Shapes': 'Formes diverses de diagramme de flux',
		'Arrow Shapes': 'Formes de flèche',
		Master: 'Forme maître',
		'Add to Quick Shapes': 'Ajouter aux formes rapides',
		'Remove from Quick Shapes': 'Retirer des formes rapides',
		'Showing the first {limit} masters; {omitted} more are not listed.':
			'Les {limit} premières formes maîtres sont affichées. {omitted} autres ne sont pas répertoriées.',
		'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.':
			'Ce fichier de gabarit n’est pas disponible ici. Les formes déjà utilisées dans le dessin se trouvent dans le gabarit du document.',
		'The master has no shapes to drop.': 'La forme maître ne contient aucune forme à déposer.',
		'A master that holds an embedded object cannot be dropped.':
			'Une forme maître qui contient un objet incorporé ne peut pas être déposée.',
		'{name}: drag onto the page, or press Enter to add it at the centre.':
			'{name} : faites glisser la forme sur la page ou appuyez sur Entrée pour l’ajouter au centre.',
	},
	'zh-CN': {
		Shapes: '形状',
		'Close Shapes': '关闭形状',
		'Open Shapes': '打开形状',
		'Search shapes': '搜索形状',
		'Search results': '搜索结果',
		'No shapes match your search.': '没有与搜索匹配的形状。',
		'More Shapes': '更多形状',
		'More Shapes: open another stencil.': '更多形状：打开另一个模具。',
		'Quick Shapes': '快速形状',
		'Quick Shapes: favourite masters of every open stencil.':
			'快速形状：所有打开的模具中常用的主控形状。',
		'No Quick Shapes. Right-click a master to add it.': '没有快速形状。右键单击主控形状即可添加。',
		'Document Stencil': '文档模具',
		'New Stencil': '新建模具',
		'Stencil actions': '模具操作',
		'My Shapes': '我的形状',
		Undo: '撤消',
		'No stencil edit to undo.': '没有可撤消的模具编辑。',
		'Edit Stencil': '编辑模具',
		'Turn on Edit Stencil to change its masters.': '请开启模具编辑以更改主控形状。',
		'Save Stencil': '保存模具',
		'Add Selected Shape': '添加所选形状',
		'Rename Master': '重命名主控形状',
		'Delete Master': '删除主控形状',
		'Edit Master': '编辑主控形状',
		'Add to My Shapes': '添加到我的形状',
		'Remove from My Shapes': '从我的形状中移除',
		'Select one editable 2D shape in a drawing.': '请在绘图中选择一个可编辑的二维形状。',
		'Open the source drawing to copy this master.': '请打开源绘图以复制此主控形状。',
		'Select a top-level shape with editable plain text.': '请选择包含可编辑纯文本的顶层形状。',
		'Open Stencil': '打开模具',
		'Open Stencil...': '打开模具...',
		'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.':
			'打开模具：打开 .vssx 模具文件。不支持旧版 .vss 文件。',
		'Basic Shapes': '基本形状',
		'Basic Flowchart Shapes': '基本流程图形状',
		'Miscellaneous Flowchart Shapes': '其他流程图形状',
		'Arrow Shapes': '箭头形状',
		Master: '主控形状',
		'Add to Quick Shapes': '添加到快速形状',
		'Remove from Quick Shapes': '从快速形状中删除',
		'Showing the first {limit} masters; {omitted} more are not listed.':
			'正在显示前 {limit} 个主控形状，另有 {omitted} 个未列出。',
		'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.':
			'此处无法打开该模具文件。绘图中已使用的形状位于文档模具中。',
		'The master has no shapes to drop.': '主控形状没有可放置的形状。',
		'A master that holds an embedded object cannot be dropped.': '无法放置包含嵌入对象的主控形状。',
		'{name}: drag onto the page, or press Enter to add it at the centre.':
			'{name}：拖动到页面上，或按 Enter 键将其添加到页面中央。',
	},
	ja: {
		Shapes: '図形',
		'Close Shapes': '図形ウィンドウを閉じる',
		'Open Shapes': '図形ウィンドウを開く',
		'Search shapes': '図形の検索',
		'Search results': '検索結果',
		'No shapes match your search.': '検索に一致する図形はありません。',
		'More Shapes': 'その他の図形',
		'More Shapes: open another stencil.': 'その他の図形: 別のステンシルを開きます。',
		'Quick Shapes': 'クイック図形',
		'Quick Shapes: favourite masters of every open stencil.':
			'クイック図形: 開いているすべてのステンシルのお気に入りのマスター シェイプです。',
		'No Quick Shapes. Right-click a master to add it.':
			'クイック図形はありません。マスター シェイプを右クリックして追加してください。',
		'Document Stencil': 'ドキュメント ステンシル',
		'New Stencil': '新しいステンシル',
		'Stencil actions': 'ステンシルの操作',
		'My Shapes': '個人用図形',
		Undo: '元に戻す',
		'No stencil edit to undo.': '元に戻すステンシルの編集はありません。',
		'Edit Stencil': 'ステンシルの編集',
		'Turn on Edit Stencil to change its masters.':
			'マスター シェイプを変更するには、[ステンシルの編集] をオンにしてください。',
		'Save Stencil': 'ステンシルを保存',
		'Add Selected Shape': '選択した図形を追加',
		'Rename Master': 'マスター シェイプの名前変更',
		'Delete Master': 'マスター シェイプを削除',
		'Edit Master': 'マスター シェイプを編集',
		'Add to My Shapes': '個人用図形に追加',
		'Remove from My Shapes': '個人用図形から削除',
		'Select one editable 2D shape in a drawing.':
			'図面で編集可能な 2-D 図形を 1 つ選択してください。',
		'Open the source drawing to copy this master.':
			'このマスター シェイプをコピーするには、元の図面を開いてください。',
		'Select a top-level shape with editable plain text.':
			'編集可能な書式なしテキストを持つ最上位の図形を選択してください。',
		'Open Stencil': 'ステンシルを開く',
		'Open Stencil...': 'ステンシルを開く...',
		'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.':
			'ステンシルを開く: .vssx ステンシル ファイルを開きます。以前の .vss ファイルはサポートされていません。',
		'Basic Shapes': '基本図形',
		'Basic Flowchart Shapes': '基本フローチャート図形',
		'Miscellaneous Flowchart Shapes': 'その他のフローチャート図形',
		'Arrow Shapes': '矢印図形',
		Master: 'マスター',
		'Add to Quick Shapes': 'クイック図形に追加',
		'Remove from Quick Shapes': 'クイック図形から削除',
		'Showing the first {limit} masters; {omitted} more are not listed.':
			'先頭の {limit} 個のマスター シェイプを表示しています。ほかの {omitted} 個は一覧にありません。',
		'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.':
			'このステンシル ファイルはここでは使用できません。図面で使用済みの図形はドキュメント ステンシルにあります。',
		'The master has no shapes to drop.': 'マスター シェイプにドロップする図形がありません。',
		'A master that holds an embedded object cannot be dropped.':
			'埋め込みオブジェクトを含むマスター シェイプはドロップできません。',
		'{name}: drag onto the page, or press Enter to add it at the centre.':
			'{name}: ページにドラッグするか、Enter キーを押して中央に追加します。',
	},
	ko: {
		Shapes: '셰이프',
		'Close Shapes': '셰이프 닫기',
		'Open Shapes': '셰이프 열기',
		'Search shapes': '셰이프 검색',
		'Search results': '검색 결과',
		'No shapes match your search.': '검색과 일치하는 셰이프가 없습니다.',
		'More Shapes': '추가 셰이프',
		'More Shapes: open another stencil.': '추가 셰이프: 다른 스텐실을 엽니다.',
		'Quick Shapes': '빠른 셰이프',
		'Quick Shapes: favourite masters of every open stencil.':
			'빠른 셰이프: 열려 있는 모든 스텐실에서 즐겨 찾는 마스터 셰이프입니다.',
		'No Quick Shapes. Right-click a master to add it.':
			'빠른 셰이프가 없습니다. 마스터 셰이프를 마우스 오른쪽 단추로 클릭하여 추가하세요.',
		'Document Stencil': '문서 스텐실',
		'New Stencil': '새 스텐실',
		'Stencil actions': '스텐실 작업',
		'My Shapes': '내 셰이프',
		Undo: '실행 취소',
		'No stencil edit to undo.': '실행 취소할 스텐실 편집이 없습니다.',
		'Edit Stencil': '스텐실 편집',
		'Turn on Edit Stencil to change its masters.':
			'마스터 셰이프를 변경하려면 스텐실 편집을 켜세요.',
		'Save Stencil': '스텐실 저장',
		'Add Selected Shape': '선택한 셰이프 추가',
		'Rename Master': '마스터 셰이프 이름 바꾸기',
		'Delete Master': '마스터 셰이프 삭제',
		'Edit Master': '마스터 셰이프 편집',
		'Add to My Shapes': '내 셰이프에 추가',
		'Remove from My Shapes': '내 셰이프에서 제거',
		'Select one editable 2D shape in a drawing.':
			'드로잉에서 편집 가능한 2차원 셰이프 하나를 선택하세요.',
		'Open the source drawing to copy this master.':
			'이 마스터 셰이프를 복사하려면 원본 드로잉을 여세요.',
		'Select a top-level shape with editable plain text.':
			'편집 가능한 일반 텍스트가 있는 최상위 셰이프를 선택하세요.',
		'Open Stencil': '스텐실 열기',
		'Open Stencil...': '스텐실 열기...',
		'Open Stencil: a .vssx stencil file. Legacy .vss files are not supported.':
			'스텐실 열기: .vssx 스텐실 파일을 엽니다. 이전 .vss 파일은 지원되지 않습니다.',
		'Basic Shapes': '기본 셰이프',
		'Basic Flowchart Shapes': '기본 순서도 셰이프',
		'Miscellaneous Flowchart Shapes': '기타 순서도 셰이프',
		'Arrow Shapes': '화살표 셰이프',
		Master: '마스터',
		'Add to Quick Shapes': '빠른 셰이프에 추가',
		'Remove from Quick Shapes': '빠른 셰이프에서 제거',
		'Showing the first {limit} masters; {omitted} more are not listed.':
			'처음 {limit}개의 마스터 셰이프를 표시합니다. {omitted}개는 목록에 없습니다.',
		'This stencil file is not available here. Its shapes already used in the drawing are in the Document Stencil.':
			'이 스텐실 파일은 여기에서 사용할 수 없습니다. 드로잉에서 이미 사용한 셰이프는 문서 스텐실에 있습니다.',
		'The master has no shapes to drop.': '마스터 셰이프에 놓을 셰이프가 없습니다.',
		'A master that holds an embedded object cannot be dropped.':
			'포함된 개체가 있는 마스터 셰이프는 놓을 수 없습니다.',
		'{name}: drag onto the page, or press Enter to add it at the centre.':
			'{name}: 페이지로 끌거나 Enter 키를 눌러 가운데에 추가합니다.',
	},
} satisfies Record<VisioLocale, Record<keyof typeof en, string>>;
