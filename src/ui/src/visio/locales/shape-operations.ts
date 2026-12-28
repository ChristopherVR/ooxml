import type { VisioLocale } from '../ribbon-locale';

/**
 * Wording of Developer > Operations and the Behavior dialog, keyed by the English text; it loads with
 * them. Not reviewed by native speakers.
 */
export const SHAPE_OPERATION_STRINGS: Readonly<
	Record<Exclude<VisioLocale, 'en'>, Readonly<Record<string, string>>>
> = {
	de: {
		Offset: 'Versatz',
		Behavior: 'Verhalten',
		OK: 'OK',
		Cancel: 'Abbrechen',
		'Distance (in)': 'Abstand (Zoll)',
		'Type a distance above 0 and up to 1000 inches.':
			'Geben Sie einen Abstand über 0 und bis 1000 Zoll ein.',
		'Made 1 shape.': '1 Shape erstellt.',
		'Made {count} shapes.': '{count} Shapes erstellt.',
		'Changed the behavior.': 'Verhalten geändert.',
		'Show shape handles': 'Shape-Ziehpunkte anzeigen',
		'Show control handles': 'Steuerelement-Ziehpunkte anzeigen',
		'Show alignment box': 'Ausrichtungsfeld anzeigen',
		'Non-printing shape': 'Nicht druckbares Shape',
		'Add shape to groups on drop': 'Shape beim Ablegen zu Gruppen hinzufügen',
		'Edit text of group': 'Text der Gruppe bearbeiten',
		'Snap to member shapes': 'An Mitglieds-Shapes ausrichten',
		'Accept dropped shapes': 'Abgelegte Shapes aufnehmen',
		'Resize behavior': 'Verhalten beim Ändern der Größe',
		"Use group's setting": 'Einstellung der Gruppe verwenden',
		'Reposition only': 'Nur neu positionieren',
		'Scale with group': 'Mit Gruppe skalieren',
		'This viewer follows Non-printing shape, Resize behavior and Group data. The other settings are saved for Visio.':
			'Diese Ansicht beachtet „Nicht druckbares Shape“, „Verhalten beim Ändern der Größe“ und „Gruppendaten“. Die übrigen Einstellungen werden für Visio gespeichert.',
		'Group behavior': 'Verhalten der Gruppe',
		'Group selection': 'Auswahl der Gruppe',
		'Group only': 'Nur Gruppe',
		'Group first': 'Gruppe zuerst',
		'Members first': 'Mitglieder zuerst',
		'Group data': 'Gruppendaten',
		Hide: 'Ausblenden',
		'Behind member shapes': 'Hinter Mitglieds-Shapes',
		'In front of member shapes': 'Vor Mitglieds-Shapes',
		'Nothing would be left of these shapes, so they were not changed.':
			'Von diesen Shapes würde nichts übrig bleiben, daher wurden sie nicht geändert.',
		'An operation works on whole shapes at the top of the page.':
			'Ein Vorgang gilt für ganze Shapes auf der obersten Ebene des Zeichenblatts.',
		'Pictures and embedded objects have no outline for this operation.':
			'Bilder und eingebettete Objekte haben keinen Umriss für diesen Vorgang.',
		'The rounded corners of one of the shapes cannot be worked out. Take the rounding off first.':
			'Die abgerundeten Ecken eines Shapes können nicht berechnet werden. Entfernen Sie zuerst die Rundung.',
		'The outline of one of the shapes cannot be worked out exactly.':
			'Der Umriss eines der Shapes kann nicht genau berechnet werden.',
		'Offset cannot follow a curve that meets another line at a corner, or that comes to a point.':
			'Der Versatz kann keiner Kurve folgen, die an einer Ecke auf eine andere Linie trifft oder spitz zuläuft.',
		'The distance is too large for one of the outlines. Choose a smaller one.':
			'Der Abstand ist für einen der Umrisse zu groß. Wählen Sie einen kleineren.',
		'The outlines of these shapes are too complex, or lie too close to each other, for this operation.':
			'Die Umrisse dieser Shapes sind für diesen Vorgang zu komplex oder liegen zu nah beieinander.',
		'The page has no sheet IDs left for the new shapes.':
			'Auf dem Zeichenblatt sind keine Shape-IDs für die neuen Shapes mehr frei.',
		'The operation would make more than 2000 shapes.':
			'Der Vorgang würde mehr als 2000 Shapes erstellen.',
	},
	es: {
		Offset: 'Desplazamiento',
		Behavior: 'Comportamiento',
		OK: 'Aceptar',
		Cancel: 'Cancelar',
		'Distance (in)': 'Distancia (pulgadas)',
		'Type a distance above 0 and up to 1000 inches.':
			'Escriba una distancia mayor que 0 y de hasta 1000 pulgadas.',
		'Made 1 shape.': 'Se creó 1 forma.',
		'Made {count} shapes.': 'Se crearon {count} formas.',
		'Changed the behavior.': 'Se cambió el comportamiento.',
		'Show shape handles': 'Mostrar controladores de forma',
		'Show control handles': 'Mostrar controladores de control',
		'Show alignment box': 'Mostrar cuadro de alineación',
		'Non-printing shape': 'Forma no imprimible',
		'Add shape to groups on drop': 'Agregar la forma a grupos al soltarla',
		'Edit text of group': 'Editar el texto del grupo',
		'Snap to member shapes': 'Ajustar a formas integrantes',
		'Accept dropped shapes': 'Aceptar formas soltadas',
		'Resize behavior': 'Comportamiento al cambiar el tamaño',
		"Use group's setting": 'Usar la configuración del grupo',
		'Reposition only': 'Solo cambiar de posición',
		'Scale with group': 'Escalar con el grupo',
		'This viewer follows Non-printing shape, Resize behavior and Group data. The other settings are saved for Visio.':
			'Este visor aplica «Forma no imprimible», «Comportamiento al cambiar el tamaño» y «Datos del grupo». Los demás ajustes se guardan para Visio.',
		'Group behavior': 'Comportamiento del grupo',
		'Group selection': 'Selección del grupo',
		'Group only': 'Solo el grupo',
		'Group first': 'Primero el grupo',
		'Members first': 'Primero los integrantes',
		'Group data': 'Datos del grupo',
		Hide: 'Ocultar',
		'Behind member shapes': 'Detrás de las formas integrantes',
		'In front of member shapes': 'Delante de las formas integrantes',
		'Nothing would be left of these shapes, so they were not changed.':
			'No quedaría nada de estas formas, por lo que no se han cambiado.',
		'An operation works on whole shapes at the top of the page.':
			'Una operación se aplica a formas completas del nivel superior de la página.',
		'Pictures and embedded objects have no outline for this operation.':
			'Las imágenes y los objetos incrustados no tienen contorno para esta operación.',
		'The rounded corners of one of the shapes cannot be worked out. Take the rounding off first.':
			'No se pueden calcular las esquinas redondeadas de una de las formas. Quite primero el redondeo.',
		'The outline of one of the shapes cannot be worked out exactly.':
			'No se puede calcular con exactitud el contorno de una de las formas.',
		'Offset cannot follow a curve that meets another line at a corner, or that comes to a point.':
			'El desplazamiento no puede seguir una curva que se une a otra línea en una esquina o que termina en punta.',
		'The distance is too large for one of the outlines. Choose a smaller one.':
			'La distancia es demasiado grande para uno de los contornos. Elija una menor.',
		'The outlines of these shapes are too complex, or lie too close to each other, for this operation.':
			'Los contornos de estas formas son demasiado complejos o están demasiado cerca entre sí para esta operación.',
		'The page has no sheet IDs left for the new shapes.':
			'A la página no le quedan identificadores para las formas nuevas.',
		'The operation would make more than 2000 shapes.': 'La operación crearía más de 2000 formas.',
	},
	fr: {
		Offset: 'Décalage',
		Behavior: 'Comportement',
		OK: 'OK',
		Cancel: 'Annuler',
		'Distance (in)': 'Distance (po)',
		'Type a distance above 0 and up to 1000 inches.':
			'Tapez une distance supérieure à 0 et de 1000 pouces au plus.',
		'Made 1 shape.': '1 forme créée.',
		'Made {count} shapes.': '{count} formes créées.',
		'Changed the behavior.': 'Comportement modifié.',
		'Show shape handles': 'Afficher les poignées de forme',
		'Show control handles': 'Afficher les poignées de contrôle',
		'Show alignment box': 'Afficher la zone d’alignement',
		'Non-printing shape': 'Forme non imprimable',
		'Add shape to groups on drop': 'Ajouter la forme aux groupes lors du dépôt',
		'Edit text of group': 'Modifier le texte du groupe',
		'Snap to member shapes': 'Aligner sur les formes membres',
		'Accept dropped shapes': 'Accepter les formes déposées',
		'Resize behavior': 'Comportement au redimensionnement',
		"Use group's setting": 'Utiliser le paramètre du groupe',
		'Reposition only': 'Repositionner uniquement',
		'Scale with group': 'Mettre à l’échelle avec le groupe',
		'This viewer follows Non-printing shape, Resize behavior and Group data. The other settings are saved for Visio.':
			'Cette visionneuse applique « Forme non imprimable », « Comportement au redimensionnement » et « Données du groupe ». Les autres paramètres sont enregistrés pour Visio.',
		'Group behavior': 'Comportement du groupe',
		'Group selection': 'Sélection du groupe',
		'Group only': 'Groupe uniquement',
		'Group first': 'Groupe d’abord',
		'Members first': 'Membres d’abord',
		'Group data': 'Données du groupe',
		Hide: 'Masquer',
		'Behind member shapes': 'Derrière les formes membres',
		'In front of member shapes': 'Devant les formes membres',
		'Nothing would be left of these shapes, so they were not changed.':
			'Il ne resterait rien de ces formes, elles n’ont donc pas été modifiées.',
		'An operation works on whole shapes at the top of the page.':
			'Une opération porte sur des formes entières au premier niveau de la page.',
		'Pictures and embedded objects have no outline for this operation.':
			'Les images et les objets incorporés n’ont pas de contour pour cette opération.',
		'The rounded corners of one of the shapes cannot be worked out. Take the rounding off first.':
			'Les coins arrondis d’une des formes ne peuvent pas être calculés. Supprimez d’abord l’arrondi.',
		'The outline of one of the shapes cannot be worked out exactly.':
			'Le contour d’une des formes ne peut pas être calculé exactement.',
		'Offset cannot follow a curve that meets another line at a corner, or that comes to a point.':
			'Le décalage ne peut pas suivre une courbe qui rejoint une autre ligne dans un angle ou qui se termine en pointe.',
		'The distance is too large for one of the outlines. Choose a smaller one.':
			'La distance est trop grande pour l’un des contours. Choisissez-en une plus petite.',
		'The outlines of these shapes are too complex, or lie too close to each other, for this operation.':
			'Les contours de ces formes sont trop complexes ou trop proches les uns des autres pour cette opération.',
		'The page has no sheet IDs left for the new shapes.':
			'La page n’a plus d’identifiants libres pour les nouvelles formes.',
		'The operation would make more than 2000 shapes.': 'L’opération créerait plus de 2000 formes.',
	},
	'zh-CN': {
		Offset: '偏移',
		Behavior: '行为',
		OK: '确定',
		Cancel: '取消',
		'Distance (in)': '距离(英寸)',
		'Type a distance above 0 and up to 1000 inches.': '请键入大于 0 且不超过 1000 英寸的距离。',
		'Made 1 shape.': '已创建 1 个形状。',
		'Made {count} shapes.': '已创建 {count} 个形状。',
		'Changed the behavior.': '已更改行为。',
		'Show shape handles': '显示形状手柄',
		'Show control handles': '显示控制手柄',
		'Show alignment box': '显示对齐框',
		'Non-printing shape': '非打印形状',
		'Add shape to groups on drop': '放下时将形状添加到组合',
		'Edit text of group': '编辑组合的文本',
		'Snap to member shapes': '贴靠到成员形状',
		'Accept dropped shapes': '接受放下的形状',
		'Resize behavior': '调整大小行为',
		"Use group's setting": '使用组合的设置',
		'Reposition only': '仅重新定位',
		'Scale with group': '随组合缩放',
		'This viewer follows Non-printing shape, Resize behavior and Group data. The other settings are saved for Visio.':
			'此查看器会应用“非打印形状”、“调整大小行为”和“组合数据”。其他设置会保存供 Visio 使用。',
		'Group behavior': '组合行为',
		'Group selection': '组合选择',
		'Group only': '仅组合',
		'Group first': '先选组合',
		'Members first': '先选成员',
		'Group data': '组合数据',
		Hide: '隐藏',
		'Behind member shapes': '在成员形状后面',
		'In front of member shapes': '在成员形状前面',
		'Nothing would be left of these shapes, so they were not changed.':
			'这些形状将不会留下任何内容,因此未作更改。',
		'An operation works on whole shapes at the top of the page.': '操作适用于页面顶层的完整形状。',
		'Pictures and embedded objects have no outline for this operation.':
			'图片和嵌入对象没有可用于此操作的轮廓。',
		'The rounded corners of one of the shapes cannot be worked out. Take the rounding off first.':
			'无法计算其中一个形状的圆角。请先取消圆角。',
		'The outline of one of the shapes cannot be worked out exactly.':
			'无法精确计算其中一个形状的轮廓。',
		'Offset cannot follow a curve that meets another line at a corner, or that comes to a point.':
			'偏移无法沿着在拐角处与另一条线相接或收成尖点的曲线进行。',
		'The distance is too large for one of the outlines. Choose a smaller one.':
			'该距离对其中一个轮廓来说太大。请选择较小的距离。',
		'The outlines of these shapes are too complex, or lie too close to each other, for this operation.':
			'这些形状的轮廓对此操作来说过于复杂,或彼此过于接近。',
		'The page has no sheet IDs left for the new shapes.': '页面没有可用于新形状的形状 ID。',
		'The operation would make more than 2000 shapes.': '该操作将创建超过 2000 个形状。',
	},
	ja: {
		Offset: 'オフセット',
		Behavior: '動作',
		OK: 'OK',
		Cancel: 'キャンセル',
		'Distance (in)': '距離 (インチ)',
		'Type a distance above 0 and up to 1000 inches.':
			'0 より大きく 1000 インチ以下の距離を入力してください。',
		'Made 1 shape.': '1 個の図形を作成しました。',
		'Made {count} shapes.': '{count} 個の図形を作成しました。',
		'Changed the behavior.': '動作を変更しました。',
		'Show shape handles': '図形のハンドルを表示する',
		'Show control handles': 'コントロール ハンドルを表示する',
		'Show alignment box': '配置ボックスを表示する',
		'Non-printing shape': '印刷しない図形',
		'Add shape to groups on drop': 'ドロップ時に図形をグループに追加する',
		'Edit text of group': 'グループのテキストを編集する',
		'Snap to member shapes': 'メンバー図形に合わせる',
		'Accept dropped shapes': 'ドロップした図形を受け入れる',
		'Resize behavior': 'サイズ変更時の動作',
		"Use group's setting": 'グループの設定を使用する',
		'Reposition only': '位置の変更のみ',
		'Scale with group': 'グループに合わせて拡大/縮小',
		'This viewer follows Non-printing shape, Resize behavior and Group data. The other settings are saved for Visio.':
			'このビューアーは「印刷しない図形」、「サイズ変更時の動作」、「グループのデータ」に従います。その他の設定は Visio 用に保存されます。',
		'Group behavior': 'グループの動作',
		'Group selection': 'グループの選択',
		'Group only': 'グループのみ',
		'Group first': 'グループを優先',
		'Members first': 'メンバーを優先',
		'Group data': 'グループのデータ',
		Hide: '非表示',
		'Behind member shapes': 'メンバー図形の背面',
		'In front of member shapes': 'メンバー図形の前面',
		'Nothing would be left of these shapes, so they were not changed.':
			'これらの図形には何も残らないため、変更しませんでした。',
		'An operation works on whole shapes at the top of the page.':
			'操作の対象は、ページの最上位にある図形全体です。',
		'Pictures and embedded objects have no outline for this operation.':
			'画像や埋め込みオブジェクトには、この操作に使える輪郭がありません。',
		'The rounded corners of one of the shapes cannot be worked out. Take the rounding off first.':
			'いずれかの図形の丸い角を計算できません。先に角の丸みを解除してください。',
		'The outline of one of the shapes cannot be worked out exactly.':
			'いずれかの図形の輪郭を正確に計算できません。',
		'Offset cannot follow a curve that meets another line at a corner, or that comes to a point.':
			'角で別の線と接する曲線や、先のとがった曲線はオフセットできません。',
		'The distance is too large for one of the outlines. Choose a smaller one.':
			'いずれかの輪郭に対して距離が大きすぎます。小さい値を選んでください。',
		'The outlines of these shapes are too complex, or lie too close to each other, for this operation.':
			'これらの図形の輪郭は、この操作には複雑すぎるか、互いに近すぎます。',
		'The page has no sheet IDs left for the new shapes.':
			'ページには新しい図形に使える図形 ID が残っていません。',
		'The operation would make more than 2000 shapes.':
			'この操作では 2000 個を超える図形が作成されます。',
	},
	ko: {
		Offset: '오프셋',
		Behavior: '동작',
		OK: '확인',
		Cancel: '취소',
		'Distance (in)': '거리(인치)',
		'Type a distance above 0 and up to 1000 inches.':
			'0보다 크고 1000인치 이하인 거리를 입력하세요.',
		'Made 1 shape.': '셰이프 1개를 만들었습니다.',
		'Made {count} shapes.': '셰이프 {count}개를 만들었습니다.',
		'Changed the behavior.': '동작을 변경했습니다.',
		'Show shape handles': '셰이프 핸들 표시',
		'Show control handles': '제어 핸들 표시',
		'Show alignment box': '맞춤 상자 표시',
		'Non-printing shape': '인쇄하지 않는 셰이프',
		'Add shape to groups on drop': '놓을 때 그룹에 셰이프 추가',
		'Edit text of group': '그룹의 텍스트 편집',
		'Snap to member shapes': '구성원 셰이프에 맞추기',
		'Accept dropped shapes': '놓은 셰이프 받아들이기',
		'Resize behavior': '크기 조정 동작',
		"Use group's setting": '그룹의 설정 사용',
		'Reposition only': '위치만 변경',
		'Scale with group': '그룹에 맞춰 크기 조정',
		'This viewer follows Non-printing shape, Resize behavior and Group data. The other settings are saved for Visio.':
			'이 뷰어는 "인쇄하지 않는 셰이프", "크기 조정 동작", "그룹 데이터"를 따릅니다. 나머지 설정은 Visio에서 사용하도록 저장됩니다.',
		'Group behavior': '그룹 동작',
		'Group selection': '그룹 선택',
		'Group only': '그룹만',
		'Group first': '그룹 먼저',
		'Members first': '구성원 먼저',
		'Group data': '그룹 데이터',
		Hide: '숨기기',
		'Behind member shapes': '구성원 셰이프 뒤',
		'In front of member shapes': '구성원 셰이프 앞',
		'Nothing would be left of these shapes, so they were not changed.':
			'이 셰이프에서 남는 부분이 없으므로 변경하지 않았습니다.',
		'An operation works on whole shapes at the top of the page.':
			'작업은 페이지 최상위에 있는 전체 셰이프에 적용됩니다.',
		'Pictures and embedded objects have no outline for this operation.':
			'그림과 포함된 개체에는 이 작업에 사용할 윤곽이 없습니다.',
		'The rounded corners of one of the shapes cannot be worked out. Take the rounding off first.':
			'셰이프 중 하나의 둥근 모서리를 계산할 수 없습니다. 먼저 둥글게 처리를 해제하세요.',
		'The outline of one of the shapes cannot be worked out exactly.':
			'셰이프 중 하나의 윤곽을 정확하게 계산할 수 없습니다.',
		'Offset cannot follow a curve that meets another line at a corner, or that comes to a point.':
			'모서리에서 다른 선과 만나거나 뾰족하게 끝나는 곡선은 오프셋할 수 없습니다.',
		'The distance is too large for one of the outlines. Choose a smaller one.':
			'윤곽 중 하나에 비해 거리가 너무 큽니다. 더 작은 값을 선택하세요.',
		'The outlines of these shapes are too complex, or lie too close to each other, for this operation.':
			'이 셰이프들의 윤곽이 이 작업에 너무 복잡하거나 서로 너무 가깝습니다.',
		'The page has no sheet IDs left for the new shapes.':
			'페이지에 새 셰이프에 사용할 셰이프 ID가 남아 있지 않습니다.',
		'The operation would make more than 2000 shapes.':
			'이 작업은 2000개가 넘는 셰이프를 만들게 됩니다.',
	},
};

export const shapeOperationText =
	(locale: VisioLocale) =>
	(text: string): string =>
		(locale === 'en' ? undefined : SHAPE_OPERATION_STRINGS[locale][text]) ?? text;
