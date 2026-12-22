import type { VisioLocale } from '../ribbon-locale';

export const VISIO_STENCIL_STRINGS = {
	en: {
		'Shape to edit': 'Shape to edit',
		'Resize the group as a whole.': 'Resize the group as a whole.',
		'The drawing changed. Open Edit Master again.': 'The drawing changed. Open Edit Master again.',
		'The master contains an unsupported or ambiguous member.':
			'The master contains an unsupported or ambiguous member.',
		'Delete the master “{name}”?': 'Delete the master “{name}”?',
		OK: 'OK',
		Cancel: 'Cancel',
		'Legacy binary stencils (.vss, .vst) are not supported.':
			'Legacy binary stencils (.vss, .vst) are not supported.',
		'This file has no shapes.': 'This file has no shapes.',
		'This file is too large to open.': 'This file is too large to open.',
		'Missing ZIP end record': 'Missing ZIP end record',
		'Another part uses this master part.': 'Another part uses this master part.',
		'Enter a name.': 'Enter a name.',
		'The stencil exceeded the isolated editing time limit.':
			'The stencil exceeded the isolated editing time limit.',
		'The Visio stencil worker failed.': 'The Visio stencil worker failed.',
		'Stencil name': 'Stencil name',
		'Untitled Stencil': 'Untitled Stencil',
		'Master name': 'Master name',
		'New Master': 'New Master',
		'Default shape text': 'Default shape text',
		'Open the drawing for editing to change its masters.':
			'Open the drawing for editing to change its masters.',
		'Width (in)': 'Width (in)',
		'Height (in)': 'Height (in)',
		'Fill colour': 'Fill colour',
		'Line colour': 'Line colour',
		'Line weight (pt)': 'Line weight (pt)',
		'Font size (pt)': 'Font size (pt)',
		'Text colour': 'Text colour',
		Bold: 'Bold',
		Italic: 'Italic',
		Underline: 'Underline',
		'Text alignment': 'Text alignment',
		Unchanged: 'Unchanged',
		Left: 'Left',
		Center: 'Center',
		Right: 'Right',
		Justify: 'Justify',
		'Shapes that inherit from this master change with it.':
			'Shapes that inherit from this master change with it.',
		'Shapes on the drawing take their size from this master; resize them instead of the master.':
			'Shapes on the drawing take their size from this master; resize them instead of the master.',
		'Edit Master changes a master with one top-level shape.':
			'Edit Master changes a master with one top-level shape.',
		'Enter a master name between 1 and 255 characters.':
			'Enter a master name between 1 and 255 characters.',
		'A master already has that name.': 'A master already has that name.',
		'Enter plain text of up to 4096 characters.': 'Enter plain text of up to 4096 characters.',
		'Close another stencil before opening or editing this one.':
			'Close another stencil before opening or editing this one.',
		'Editing requires a .vssx or .vssm stencil.': 'Editing requires a .vssx or .vssm stencil.',
		'This master depends on another master in its original stencil.':
			'This master depends on another master in its original stencil.',
		'Select a standalone shape or copy its original master.':
			'Select a standalone shape or copy its original master.',
		'Select a standalone 2D shape without a layer.':
			'Select a standalone 2D shape without a layer.',
		'The selected shape needs a positive width and height.':
			'The selected shape needs a positive width and height.',
		'The shape and stencil use different Visio namespaces.':
			'The shape and stencil use different Visio namespaces.',
		'The selected shape uses a non-default font.': 'The selected shape uses a non-default font.',
		'Another master entry uses this master part.': 'Another master entry uses this master part.',
	},
	de: {
		'Shape to edit': 'Zu bearbeitendes Shape',
		'Resize the group as a whole.': 'Ändern Sie die Größe der gesamten Gruppe.',
		'The drawing changed. Open Edit Master again.':
			'Die Zeichnung wurde geändert. Öffnen Sie „Master bearbeiten“ erneut.',
		'The master contains an unsupported or ambiguous member.':
			'Die Masterform enthält ein nicht unterstütztes oder nicht eindeutig zugeordnetes Shape.',
		'Delete the master “{name}”?': 'Masterform „{name}“ löschen?',
		OK: 'OK',
		Cancel: 'Abbrechen',
		'Legacy binary stencils (.vss, .vst) are not supported.':
			'Ältere binäre Schablonen (.vss, .vst) werden nicht unterstützt.',
		'This file has no shapes.': 'Diese Datei enthält keine Shapes.',
		'This file is too large to open.': 'Diese Datei ist zu groß zum Öffnen.',
		'Missing ZIP end record': 'Der ZIP-Enddatensatz fehlt',
		'Another part uses this master part.': 'Ein anderer Teil verwendet diesen Masterteil.',
		'Enter a name.': 'Geben Sie einen Namen ein.',
		'The stencil exceeded the isolated editing time limit.':
			'Die Schablonenbearbeitung hat das Zeitlimit überschritten.',
		'The Visio stencil worker failed.':
			'Die Hintergrundverarbeitung der Visio-Schablone ist fehlgeschlagen.',
		'Stencil name': 'Schablonenname',
		'Untitled Stencil': 'Unbenannte Schablone',
		'Master name': 'Mastername',
		'New Master': 'Neue Masterform',
		'Default shape text': 'Standardtext der Form',
		'Open the drawing for editing to change its masters.':
			'Öffnen Sie die Zeichnung zum Bearbeiten, um ihre Masterformen zu ändern.',
		'Width (in)': 'Breite (in)',
		'Height (in)': 'Höhe (in)',
		'Fill colour': 'Füllfarbe',
		'Line colour': 'Linienfarbe',
		'Line weight (pt)': 'Linienstärke (pt)',
		'Font size (pt)': 'Schriftgrad (pt)',
		'Text colour': 'Textfarbe',
		Bold: 'Fett',
		Italic: 'Kursiv',
		Underline: 'Unterstrichen',
		'Text alignment': 'Textausrichtung',
		Unchanged: 'Unverändert',
		Left: 'Links',
		Center: 'Zentriert',
		Right: 'Rechts',
		Justify: 'Blocksatz',
		'Shapes that inherit from this master change with it.':
			'Formen, die von dieser Masterform erben, ändern sich mit.',
		'Shapes on the drawing take their size from this master; resize them instead of the master.':
			'Formen in der Zeichnung übernehmen ihre Größe von dieser Masterform; ändern Sie stattdessen die Größe der Formen.',
		'Edit Master changes a master with one top-level shape.':
			'„Masterform bearbeiten“ ändert eine Masterform mit einer Form auf oberster Ebene.',
		'Enter a master name between 1 and 255 characters.':
			'Geben Sie einen Masterformnamen mit 1 bis 255 Zeichen ein.',
		'A master already has that name.': 'Eine Masterform hat bereits diesen Namen.',
		'Enter plain text of up to 4096 characters.':
			'Geben Sie Klartext mit höchstens 4096 Zeichen ein.',
		'Close another stencil before opening or editing this one.':
			'Schließen Sie eine andere Schablone, bevor Sie diese öffnen oder bearbeiten.',
		'Editing requires a .vssx or .vssm stencil.':
			'Zum Bearbeiten ist eine .vssx- oder .vssm-Schablone erforderlich.',
		'This master depends on another master in its original stencil.':
			'Diese Masterform hängt von einer anderen Masterform in ihrer ursprünglichen Schablone ab.',
		'Select a standalone shape or copy its original master.':
			'Wählen Sie eine eigenständige Form oder kopieren Sie ihre ursprüngliche Masterform.',
		'Select a standalone 2D shape without a layer.':
			'Wählen Sie eine eigenständige 2D-Form ohne Ebene.',
		'The selected shape needs a positive width and height.':
			'Die ausgewählte Form benötigt eine positive Breite und Höhe.',
		'The shape and stencil use different Visio namespaces.':
			'Form und Schablone verwenden unterschiedliche Visio-Namespaces.',
		'The selected shape uses a non-default font.':
			'Die ausgewählte Form verwendet eine andere Schriftart als die Standardschrift.',
		'Another master entry uses this master part.':
			'Ein anderer Mastereintrag verwendet diesen Masterteil.',
	},
	es: {
		'Shape to edit': 'Forma que se editará',
		'Resize the group as a whole.': 'Cambie el tamaño de todo el grupo.',
		'The drawing changed. Open Edit Master again.':
			'El dibujo ha cambiado. Vuelva a abrir Editar patrón.',
		'The master contains an unsupported or ambiguous member.':
			'El patrón contiene una forma no compatible o que no se puede identificar de forma inequívoca.',
		'Delete the master “{name}”?': '¿Eliminar la forma maestra «{name}»?',
		OK: 'Aceptar',
		Cancel: 'Cancelar',
		'Legacy binary stencils (.vss, .vst) are not supported.':
			'No se admiten las plantillas binarias antiguas (.vss, .vst).',
		'This file has no shapes.': 'Este archivo no tiene formas.',
		'This file is too large to open.': 'Este archivo es demasiado grande para abrirlo.',
		'Missing ZIP end record': 'Falta el registro de fin del ZIP',
		'Another part uses this master part.': 'Otra parte usa esta parte maestra.',
		'Enter a name.': 'Escriba un nombre.',
		'The stencil exceeded the isolated editing time limit.':
			'La edición aislada de la plantilla superó el límite de tiempo.',
		'The Visio stencil worker failed.': 'Error en el proceso de la plantilla de Visio.',
		'Stencil name': 'Nombre de la plantilla',
		'Untitled Stencil': 'Plantilla sin título',
		'Master name': 'Nombre de la forma maestra',
		'New Master': 'Nueva forma maestra',
		'Default shape text': 'Texto predeterminado de la forma',
		'Open the drawing for editing to change its masters.':
			'Abra el dibujo para editarlo y cambiar sus formas maestras.',
		'Width (in)': 'Ancho (pulg.)',
		'Height (in)': 'Alto (pulg.)',
		'Fill colour': 'Color de relleno',
		'Line colour': 'Color de línea',
		'Line weight (pt)': 'Grosor de línea (pt)',
		'Font size (pt)': 'Tamaño de fuente (pt)',
		'Text colour': 'Color del texto',
		Bold: 'Negrita',
		Italic: 'Cursiva',
		Underline: 'Subrayado',
		'Text alignment': 'Alineación del texto',
		Unchanged: 'Sin cambios',
		Left: 'Izquierda',
		Center: 'Centro',
		Right: 'Derecha',
		Justify: 'Justificar',
		'Shapes that inherit from this master change with it.':
			'Las formas que heredan de esta forma maestra cambian con ella.',
		'Shapes on the drawing take their size from this master; resize them instead of the master.':
			'Las formas del dibujo toman su tamaño de esta forma maestra; cambie el tamaño de las formas en su lugar.',
		'Edit Master changes a master with one top-level shape.':
			'Editar forma maestra cambia una forma maestra con una sola forma de nivel superior.',
		'Enter a master name between 1 and 255 characters.':
			'Escriba un nombre de forma maestra de entre 1 y 255 caracteres.',
		'A master already has that name.': 'Ya existe una forma maestra con ese nombre.',
		'Enter plain text of up to 4096 characters.':
			'Escriba texto sin formato de hasta 4096 caracteres.',
		'Close another stencil before opening or editing this one.':
			'Cierre otra plantilla antes de abrir o editar esta.',
		'Editing requires a .vssx or .vssm stencil.':
			'La edición requiere una plantilla .vssx o .vssm.',
		'This master depends on another master in its original stencil.':
			'Esta forma maestra depende de otra forma maestra en su plantilla original.',
		'Select a standalone shape or copy its original master.':
			'Seleccione una forma independiente o copie su forma maestra original.',
		'Select a standalone 2D shape without a layer.':
			'Seleccione una forma 2D independiente sin capa.',
		'The selected shape needs a positive width and height.':
			'La forma seleccionada necesita un ancho y un alto positivos.',
		'The shape and stencil use different Visio namespaces.':
			'La forma y la plantilla usan distintos espacios de nombres de Visio.',
		'The selected shape uses a non-default font.':
			'La forma seleccionada usa una fuente distinta de la predeterminada.',
		'Another master entry uses this master part.': 'Otra entrada maestra usa esta parte maestra.',
	},
	fr: {
		'Shape to edit': 'Forme à modifier',
		'Resize the group as a whole.': 'Redimensionnez le groupe entier.',
		'The drawing changed. Open Edit Master again.':
			'Le dessin a changé. Rouvrez la commande Modifier la forme de base.',
		'The master contains an unsupported or ambiguous member.':
			'La forme de base contient un membre non pris en charge ou ambigu.',
		'Delete the master “{name}”?': 'Supprimer la forme de base « {name} » ?',
		OK: 'Valider',
		Cancel: 'Annuler',
		'Legacy binary stencils (.vss, .vst) are not supported.':
			'Les anciens gabarits binaires (.vss, .vst) ne sont pas pris en charge.',
		'This file has no shapes.': 'Ce fichier ne contient aucune forme.',
		'This file is too large to open.': 'Ce fichier est trop volumineux pour être ouvert.',
		'Missing ZIP end record': 'L’enregistrement de fin du ZIP est manquant',
		'Another part uses this master part.':
			'Une autre partie utilise cette partie de forme de base.',
		'Enter a name.': 'Saisissez un nom.',
		'The stencil exceeded the isolated editing time limit.':
			'La modification isolée du gabarit a dépassé le délai autorisé.',
		'The Visio stencil worker failed.': 'Le traitement du gabarit Visio a échoué.',
		'Stencil name': 'Nom du gabarit',
		'Untitled Stencil': 'Gabarit sans titre',
		'Master name': 'Nom de la forme de base',
		'New Master': 'Nouvelle forme de base',
		'Default shape text': 'Texte par défaut de la forme',
		'Open the drawing for editing to change its masters.':
			'Ouvrez le dessin en modification pour changer ses formes de base.',
		'Width (in)': 'Largeur (po)',
		'Height (in)': 'Hauteur (po)',
		'Fill colour': 'Couleur de remplissage',
		'Line colour': 'Couleur du trait',
		'Line weight (pt)': 'Épaisseur du trait (pt)',
		'Font size (pt)': 'Taille de police (pt)',
		'Text colour': 'Couleur du texte',
		Bold: 'Gras',
		Italic: 'Italique',
		Underline: 'Souligné',
		'Text alignment': 'Alignement du texte',
		Unchanged: 'Inchangé',
		Left: 'Gauche',
		Center: 'Centre',
		Right: 'Droite',
		Justify: 'Justifié',
		'Shapes that inherit from this master change with it.':
			'Les formes qui héritent de cette forme de base changent avec elle.',
		'Shapes on the drawing take their size from this master; resize them instead of the master.':
			'Les formes du dessin prennent leur taille de cette forme de base ; redimensionnez plutôt les formes.',
		'Edit Master changes a master with one top-level shape.':
			'Modifier la forme de base change une forme de base comportant une seule forme de premier niveau.',
		'Enter a master name between 1 and 255 characters.':
			'Saisissez un nom de forme de base de 1 à 255 caractères.',
		'A master already has that name.': 'Une forme de base porte déjà ce nom.',
		'Enter plain text of up to 4096 characters.':
			'Saisissez au maximum 4 096 caractères de texte brut.',
		'Close another stencil before opening or editing this one.':
			'Fermez un autre gabarit avant d’ouvrir ou de modifier celui-ci.',
		'Editing requires a .vssx or .vssm stencil.':
			'La modification nécessite un gabarit .vssx ou .vssm.',
		'This master depends on another master in its original stencil.':
			'Cette forme de base dépend d’une autre forme de base dans son gabarit d’origine.',
		'Select a standalone shape or copy its original master.':
			'Sélectionnez une forme autonome ou copiez sa forme de base d’origine.',
		'Select a standalone 2D shape without a layer.':
			'Sélectionnez une forme 2D autonome sans calque.',
		'The selected shape needs a positive width and height.':
			'La forme sélectionnée doit avoir une largeur et une hauteur positives.',
		'The shape and stencil use different Visio namespaces.':
			'La forme et le gabarit utilisent des espaces de noms Visio différents.',
		'The selected shape uses a non-default font.':
			'La forme sélectionnée utilise une police différente de la police par défaut.',
		'Another master entry uses this master part.':
			'Une autre entrée utilise cette partie de forme de base.',
	},
	'zh-CN': {
		'Shape to edit': '要编辑的形状',
		'Resize the group as a whole.': '请调整整个组的大小。',
		'The drawing changed. Open Edit Master again.': '绘图已更改。请重新打开“编辑主控形状”。',
		'The master contains an unsupported or ambiguous member.':
			'主控形状包含不受支持或无法唯一识别的成员。',
		'Delete the master “{name}”?': '删除主控形状“{name}”？',
		OK: '确定',
		Cancel: '取消',
		'Legacy binary stencils (.vss, .vst) are not supported.':
			'不支持旧版二进制模具（.vss、.vst）。',
		'This file has no shapes.': '此文件不包含任何形状。',
		'This file is too large to open.': '此文件过大，无法打开。',
		'Missing ZIP end record': '缺少 ZIP 结束记录',
		'Another part uses this master part.': '另一个部件正在使用此主控形状部件。',
		'Enter a name.': '请输入名称。',
		'The stencil exceeded the isolated editing time limit.': '模具已超过隔离编辑时限。',
		'The Visio stencil worker failed.': 'Visio 模具后台处理失败。',
		'Stencil name': '模具名称',
		'Untitled Stencil': '未命名模具',
		'Master name': '主控形状名称',
		'New Master': '新建主控形状',
		'Default shape text': '默认形状文本',
		'Open the drawing for editing to change its masters.': '打开绘图进行编辑以更改其主控形状。',
		'Width (in)': '宽度(英寸)',
		'Height (in)': '高度(英寸)',
		'Fill colour': '填充颜色',
		'Line colour': '线条颜色',
		'Line weight (pt)': '线条粗细(磅)',
		'Font size (pt)': '字号(磅)',
		'Text colour': '文本颜色',
		Bold: '加粗',
		Italic: '倾斜',
		Underline: '下划线',
		'Text alignment': '文本对齐',
		Unchanged: '不变',
		Left: '左对齐',
		Center: '居中',
		Right: '右对齐',
		Justify: '两端对齐',
		'Shapes that inherit from this master change with it.': '继承此主控形状的形状会随之更改。',
		'Shapes on the drawing take their size from this master; resize them instead of the master.':
			'绘图中的形状从此主控形状获取大小；请改为调整这些形状的大小。',
		'Edit Master changes a master with one top-level shape.':
			'“编辑主控形状”只能更改具有一个顶层形状的主控形状。',
		'Enter a master name between 1 and 255 characters.': '请输入 1 到 255 个字符的主控形状名称。',
		'A master already has that name.': '已有同名主控形状。',
		'Enter plain text of up to 4096 characters.': '请输入不超过 4096 个字符的纯文本。',
		'Close another stencil before opening or editing this one.':
			'请先关闭另一个模具，然后打开或编辑此模具。',
		'Editing requires a .vssx or .vssm stencil.': '编辑需要 .vssx 或 .vssm 模具。',
		'This master depends on another master in its original stencil.':
			'此主控形状依赖原始模具中的另一个主控形状。',
		'Select a standalone shape or copy its original master.':
			'请选择一个独立形状，或复制其原始主控形状。',
		'Select a standalone 2D shape without a layer.': '请选择一个不在图层上的独立二维形状。',
		'The selected shape needs a positive width and height.': '所选形状的宽度和高度必须为正值。',
		'The shape and stencil use different Visio namespaces.':
			'形状和模具使用不同的 Visio 命名空间。',
		'The selected shape uses a non-default font.': '所选形状使用非默认字体。',
		'Another master entry uses this master part.': '另一个主控形状条目正在使用此部件。',
	},
	ja: {
		'Shape to edit': '編集する図形',
		'Resize the group as a whole.': 'グループ全体のサイズを変更してください。',
		'The drawing changed. Open Edit Master again.':
			'図面が変更されました。もう一度 [マスター シェイプの編集] を開いてください。',
		'The master contains an unsupported or ambiguous member.':
			'マスター シェイプに、サポートされていないか一意に特定できないメンバーが含まれています。',
		'Delete the master “{name}”?': 'マスター シェイプ「{name}」を削除しますか?',
		OK: 'OK',
		Cancel: 'キャンセル',
		'Legacy binary stencils (.vss, .vst) are not supported.':
			'以前のバイナリ形式のステンシル (.vss、.vst) はサポートされていません。',
		'This file has no shapes.': 'このファイルには図形がありません。',
		'This file is too large to open.': 'このファイルは大きすぎて開けません。',
		'Missing ZIP end record': 'ZIP の終端レコードがありません',
		'Another part uses this master part.':
			'別のパーツがこのマスター シェイプ パーツを使用しています。',
		'Enter a name.': '名前を入力してください。',
		'The stencil exceeded the isolated editing time limit.':
			'ステンシルが分離編集の制限時間を超えました。',
		'The Visio stencil worker failed.': 'Visio ステンシル ワーカーが失敗しました。',
		'Stencil name': 'ステンシル名',
		'Untitled Stencil': '無題のステンシル',
		'Master name': 'マスター シェイプ名',
		'New Master': '新しいマスター シェイプ',
		'Default shape text': '図形の既定のテキスト',
		'Open the drawing for editing to change its masters.':
			'マスター シェイプを変更するには、図面を編集用に開いてください。',
		'Width (in)': '幅 (インチ)',
		'Height (in)': '高さ (インチ)',
		'Fill colour': '塗りつぶしの色',
		'Line colour': '線の色',
		'Line weight (pt)': '線の太さ (pt)',
		'Font size (pt)': 'フォント サイズ (pt)',
		'Text colour': '文字の色',
		Bold: '太字',
		Italic: '斜体',
		Underline: '下線',
		'Text alignment': '文字の配置',
		Unchanged: '変更なし',
		Left: '左',
		Center: '中央',
		Right: '右',
		Justify: '両端揃え',
		'Shapes that inherit from this master change with it.':
			'このマスター シェイプを継承する図形も一緒に変更されます。',
		'Shapes on the drawing take their size from this master; resize them instead of the master.':
			'図面の図形はこのマスター シェイプからサイズを取得します。マスター シェイプではなく図形のサイズを変更してください。',
		'Edit Master changes a master with one top-level shape.':
			'[マスター シェイプの編集] で変更できるのは、最上位の図形が 1 つのマスター シェイプです。',
		'Enter a master name between 1 and 255 characters.':
			'1 ～ 255 文字のマスター シェイプ名を入力してください。',
		'A master already has that name.': '同じ名前のマスター シェイプが既にあります。',
		'Enter plain text of up to 4096 characters.':
			'4096 文字以内の書式なしテキストを入力してください。',
		'Close another stencil before opening or editing this one.':
			'このステンシルを開くか編集する前に、別のステンシルを閉じてください。',
		'Editing requires a .vssx or .vssm stencil.':
			'編集するには .vssx または .vssm ステンシルが必要です。',
		'This master depends on another master in its original stencil.':
			'このマスター シェイプは、元のステンシル内の別のマスター シェイプに依存しています。',
		'Select a standalone shape or copy its original master.':
			'独立した図形を選択するか、元のマスター シェイプをコピーしてください。',
		'Select a standalone 2D shape without a layer.':
			'レイヤーに属していない独立した 2-D 図形を選択してください。',
		'The selected shape needs a positive width and height.':
			'選択した図形には正の幅と高さが必要です。',
		'The shape and stencil use different Visio namespaces.':
			'図形とステンシルは異なる Visio 名前空間を使用しています。',
		'The selected shape uses a non-default font.':
			'選択した図形は既定以外のフォントを使用しています。',
		'Another master entry uses this master part.':
			'別のマスター シェイプのエントリがこのマスター シェイプ パーツを使用しています。',
	},
	ko: {
		'Shape to edit': '편집할 셰이프',
		'Resize the group as a whole.': '그룹 전체의 크기를 조정하세요.',
		'The drawing changed. Open Edit Master again.':
			'드로잉이 변경되었습니다. 마스터 셰이프 편집을 다시 여세요.',
		'The master contains an unsupported or ambiguous member.':
			'마스터 셰이프에 지원되지 않거나 모호한 구성원이 있습니다.',
		'Delete the master “{name}”?': '"{name}" 마스터 셰이프를 삭제하시겠습니까?',
		OK: '확인',
		Cancel: '취소',
		'Legacy binary stencils (.vss, .vst) are not supported.':
			'이전 바이너리 스텐실(.vss, .vst)은 지원되지 않습니다.',
		'This file has no shapes.': '이 파일에는 셰이프가 없습니다.',
		'This file is too large to open.': '이 파일은 너무 커서 열 수 없습니다.',
		'Missing ZIP end record': 'ZIP 끝 레코드가 없습니다',
		'Another part uses this master part.': '다른 파트에서 이 마스터 셰이프 파트를 사용합니다.',
		'Enter a name.': '이름을 입력하세요.',
		'The stencil exceeded the isolated editing time limit.':
			'스텐실이 격리 편집 시간 제한을 초과했습니다.',
		'The Visio stencil worker failed.': 'Visio 스텐실 작업자가 실패했습니다.',
		'Stencil name': '스텐실 이름',
		'Untitled Stencil': '제목 없는 스텐실',
		'Master name': '마스터 셰이프 이름',
		'New Master': '새 마스터 셰이프',
		'Default shape text': '셰이프 기본 텍스트',
		'Open the drawing for editing to change its masters.':
			'마스터 셰이프를 변경하려면 편집용으로 드로잉을 여세요.',
		'Width (in)': '너비(인치)',
		'Height (in)': '높이(인치)',
		'Fill colour': '채우기 색',
		'Line colour': '선 색',
		'Line weight (pt)': '선 두께(pt)',
		'Font size (pt)': '글꼴 크기(pt)',
		'Text colour': '텍스트 색',
		Bold: '굵게',
		Italic: '기울임꼴',
		Underline: '밑줄',
		'Text alignment': '텍스트 맞춤',
		Unchanged: '변경 안 됨',
		Left: '왼쪽',
		Center: '가운데',
		Right: '오른쪽',
		Justify: '양쪽',
		'Shapes that inherit from this master change with it.':
			'이 마스터 셰이프를 상속하는 셰이프도 함께 변경됩니다.',
		'Shapes on the drawing take their size from this master; resize them instead of the master.':
			'드로잉의 셰이프는 이 마스터 셰이프에서 크기를 가져옵니다. 마스터 셰이프 대신 셰이프의 크기를 조정하세요.',
		'Edit Master changes a master with one top-level shape.':
			'마스터 셰이프 편집은 최상위 셰이프가 하나인 마스터 셰이프를 변경합니다.',
		'Enter a master name between 1 and 255 characters.':
			'1자에서 255자 사이의 마스터 셰이프 이름을 입력하세요.',
		'A master already has that name.': '같은 이름의 마스터 셰이프가 이미 있습니다.',
		'Enter plain text of up to 4096 characters.': '최대 4096자의 일반 텍스트를 입력하세요.',
		'Close another stencil before opening or editing this one.':
			'이 스텐실을 열거나 편집하기 전에 다른 스텐실을 닫으세요.',
		'Editing requires a .vssx or .vssm stencil.':
			'편집하려면 .vssx 또는 .vssm 스텐실이 필요합니다.',
		'This master depends on another master in its original stencil.':
			'이 마스터 셰이프는 원본 스텐실의 다른 마스터 셰이프에 종속되어 있습니다.',
		'Select a standalone shape or copy its original master.':
			'독립 셰이프를 선택하거나 원본 마스터 셰이프를 복사하세요.',
		'Select a standalone 2D shape without a layer.':
			'레이어가 없는 독립 2차원 셰이프를 선택하세요.',
		'The selected shape needs a positive width and height.':
			'선택한 셰이프의 너비와 높이는 양수여야 합니다.',
		'The shape and stencil use different Visio namespaces.':
			'셰이프와 스텐실이 서로 다른 Visio 네임스페이스를 사용합니다.',
		'The selected shape uses a non-default font.':
			'선택한 셰이프에서 기본값이 아닌 글꼴을 사용합니다.',
		'Another master entry uses this master part.':
			'다른 마스터 항목에서 이 마스터 셰이프 파트를 사용합니다.',
	},
} satisfies Record<VisioLocale, Record<string, string>>;
