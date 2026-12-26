import type { Translations } from './types';

/** The question, the message bar and the refusals for a macro of another workbook. */
export const LINKED_MACRO_STRINGS: Translations = {
	'The macro {name} is in another workbook. You are asked before that workbook is opened.': [
		'La macro {name} se trouve dans un autre classeur. Une confirmation vous est demandée avant l’ouverture de ce classeur.',
		'Das Makro {name} befindet sich in einer anderen Arbeitsmappe. Sie werden gefragt, bevor diese Arbeitsmappe geöffnet wird.',
		'La macro {name} está en otro libro. Se le pedirá confirmación antes de abrir ese libro.',
		'宏 {name} 位于另一个工作簿中。打开该工作簿之前会先询问您。',
		'マクロ {name} は別のブックにあります。そのブックを開く前に確認が表示されます。',
		'매크로 {name}은(는) 다른 통합 문서에 있습니다. 해당 통합 문서를 열기 전에 확인을 요청합니다.',
	],
	'Open Linked Workbook': [
		'Ouvrir le classeur lié',
		'Verknüpfte Arbeitsmappe öffnen',
		'Abrir libro vinculado',
		'打开链接的工作簿',
		'リンクされたブックを開く',
		'연결된 통합 문서 열기',
	],
	'This macro is in another workbook, which must be opened before the macro can run. Open it only if you trust its source.':
		[
			'Cette macro se trouve dans un autre classeur, qui doit être ouvert pour que la macro puisse s’exécuter. Ouvrez-le uniquement si vous faites confiance à sa source.',
			'Dieses Makro befindet sich in einer anderen Arbeitsmappe, die geöffnet werden muss, damit das Makro ausgeführt werden kann. Öffnen Sie sie nur, wenn Sie der Quelle vertrauen.',
			'Esta macro está en otro libro, que debe abrirse para poder ejecutarla. Ábralo solo si confía en su origen.',
			'此宏位于另一个工作簿中，必须先打开该工作簿才能运行宏。仅当您信任其来源时才打开。',
			'このマクロは別のブックにあり、実行するにはそのブックを開く必要があります。発行元を信頼できる場合にのみ開いてください。',
			'이 매크로는 다른 통합 문서에 있으며, 실행하려면 해당 통합 문서를 열어야 합니다. 원본을 신뢰하는 경우에만 여세요.',
		],
	'Workbook:': ['Classeur :', 'Arbeitsmappe:', 'Libro:', '工作簿:', 'ブック:', '통합 문서:'],
	'Link address:': [
		'Adresse du lien :',
		'Verknüpfungsadresse:',
		'Dirección del vínculo:',
		'链接地址:',
		'リンク先:',
		'연결 주소:',
	],
	'You choose the file in the next step.': [
		'Vous choisirez le fichier à l’étape suivante.',
		'Im nächsten Schritt wählen Sie die Datei aus.',
		'Elegirá el archivo en el paso siguiente.',
		'您将在下一步中选择文件。',
		'次の手順でファイルを選択します。',
		'다음 단계에서 파일을 선택합니다.',
	],
	'Cannot run the macro {name}. It may not be available in {file}, or macros may be disabled.': [
		'Impossible d’exécuter la macro {name}. Elle n’est peut-être pas disponible dans {file}, ou les macros sont peut-être désactivées.',
		'Das Makro {name} kann nicht ausgeführt werden. Möglicherweise ist es in {file} nicht verfügbar, oder Makros sind deaktiviert.',
		'No se puede ejecutar la macro {name}. Es posible que no esté disponible en {file} o que las macros estén deshabilitadas.',
		'无法运行宏 {name}。该宏可能在 {file} 中不可用，或者宏已被禁用。',
		'マクロ {name} を実行できません。{file} でこのマクロを使用できないか、マクロが無効になっている可能性があります。',
		'매크로 {name}을(를) 실행할 수 없습니다. {file}에서 사용할 수 없거나 매크로가 사용하지 않도록 설정되었을 수 있습니다.',
	],
	'{file} cannot be opened because a workbook with the same name is already open.': [
		'Impossible d’ouvrir {file}, car un classeur du même nom est déjà ouvert.',
		'{file} kann nicht geöffnet werden, da bereits eine Arbeitsmappe mit demselben Namen geöffnet ist.',
		'No se puede abrir {file} porque ya hay abierto un libro con el mismo nombre.',
		'无法打开 {file}，因为已打开同名的工作簿。',
		'同じ名前のブックが既に開いているため、{file} を開けません。',
		'같은 이름의 통합 문서가 이미 열려 있으므로 {file}을(를) 열 수 없습니다.',
	],
	'Only {count} linked workbooks can be open at once. Close this workbook and open it again to use another one.':
		[
			'Seuls {count} classeurs liés peuvent être ouverts en même temps. Fermez ce classeur et rouvrez-le pour en utiliser un autre.',
			'Es können nur {count} verknüpfte Arbeitsmappen gleichzeitig geöffnet sein. Schließen Sie diese Arbeitsmappe und öffnen Sie sie erneut, um eine andere zu verwenden.',
			'Solo puede haber {count} libros vinculados abiertos a la vez. Cierre este libro y vuelva a abrirlo para usar otro.',
			'最多只能同时打开 {count} 个链接的工作簿。请关闭此工作簿并重新打开，以使用其他工作簿。',
			'同時に開けるリンクされたブックは {count} 個までです。別のブックを使用するには、このブックを閉じて開き直してください。',
			'연결된 통합 문서는 한 번에 {count}개까지만 열 수 있습니다. 다른 통합 문서를 사용하려면 이 통합 문서를 닫았다가 다시 여세요.',
		],
};
