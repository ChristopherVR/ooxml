/**
 * Visio ribbon strings for the ko locale (text),
 * keyed by the English text. Terms checked against Microsoft's published
 * Korean terms, 2026-12-24 (docs/shared/japanese-korean-terms.md); not read by a native speaker.
 */
export const koText: Readonly<Record<string, string>> = {
	'Insert a picture from this device (up to 8 MB).': '이 장치에서 그림을 삽입합니다(최대 8MB).',
	'{file} cannot be inserted. {reason}': '{file}을(를) 삽입할 수 없습니다. {reason}',
	'Unreadable picture.': '그림을 읽을 수 없습니다.',
	'Connects {from} to {to}': '{from}과(와) {to}을(를) 연결',
	'This chart contains unsupported content and is read-only. Its original workbook is preserved.':
		'이 차트에는 지원되지 않는 콘텐츠가 있어 읽기 전용입니다. 원본 통합 문서는 보존됩니다.',
	'Diagram controls': '다이어그램 컨트롤',
	'Home commands': '홈 탭 명령',
	'Insert commands': '삽입 탭 명령',
	'Design commands': '디자인 탭 명령',
	'Data commands': '데이터 탭 명령',
	'Process commands': '프로세스 탭 명령',
	'Review commands': '검토 탭 명령',
	'View commands': '보기 탭 명령',
	'Help commands': '도움말 탭 명령',
	'Font Size': '글꼴 크기',
	'Shape Data Window': '셰이프 데이터 창',
	'External Data Window': '외부 데이터 창',
	'Open the External Data window after import': '가져온 후 외부 데이터 창 열기',
	'Applies to Quick Import and Custom Import.':
		'빠른 가져오기 및 사용자 지정 가져오기에 적용됩니다.',
	'Data Graphic Fields': '데이터 그래픽 필드',
	'Issues Window': '문제 창',
	Ruler: '눈금자',
	Grid: '눈금',
	'Page Breaks': '페이지 나누기',
	Guides: '안내선',
	'Dynamic Grid': '동적 눈금',
	AutoConnect: '자동 연결',
	'Connection Points': '연결점',
	'Font options (Text dialog)': '글꼴 옵션(텍스트 대화 상자)',
	'Paragraph options (Text dialog)': '단락 옵션(텍스트 대화 상자)',
	'Format Shape': '셰이프 서식',
	'Layout options': '레이아웃 옵션',
	'Ruler & Grid': '눈금자 및 눈금',
	'Snap & Glue': '맞추기 및 붙이기',
	'More Colors...': '다른 색...',
	'No Fill': '채우기 없음',
	'No Line': '선 없음',
	'Tell me what you want to do': '원하는 작업을 알려 주세요',
	"Theme styles from the drawing's theme. A drawing without a theme gets the fixed Office colours shown here.":
		'드로잉 테마의 스타일입니다. 테마가 없는 드로잉에는 여기에 표시된 고정 Office 색이 적용됩니다.',
	'Select one shape to change.': '변경할 셰이프를 하나 선택하세요.',
	'Open a .vsdx file to insert diagram parts.':
		'다이어그램 구성 요소를 삽입하려면 .vsdx 파일을 여세요.',
	'Apply a theme to the current page.': '현재 페이지에 테마를 적용합니다.',
	'Quick-styled shapes take its colours; text keeps its own font.':
		'빠른 스타일을 적용한 셰이프는 테마 색을 사용하고 텍스트는 자체 글꼴을 유지합니다.',
	"Pick one of the current theme's four colour variants.":
		'현재 테마의 네 가지 색 적용 중 하나를 선택합니다.',
	'Open a .vsdx file to add backgrounds.': '배경을 추가하려면 .vsdx 파일을 여세요.',
	'Open a .vsdx file to lay out its shapes.': '셰이프를 레이아웃하려면 .vsdx 파일을 여세요.',
	'open a .vsdx file to lay out its shapes.': '셰이프를 레이아웃하려면 .vsdx 파일을 여세요.',
	'Custom theme colour sets are not written yet; pick a theme or variant.':
		'사용자 지정 테마 색 집합은 아직 작성할 수 없습니다. 테마 또는 적용을 선택하세요.',
	'DWG and DXF import is not supported.': 'DWG 및 DXF 가져오기는 지원되지 않습니다.',
	'Data graphics are placed at their default position; this option is not built yet.':
		'데이터 그래픽은 기본 위치에 배치됩니다. 이 옵션은 아직 구현되지 않았습니다.',
	'Embedded Excel charts are not supported.': '포함된 Excel 차트는 지원되지 않습니다.',
	'Insert Object': '개체 삽입',
	Cancel: '취소',
	'Unsaved changes': '저장되지 않은 변경 내용',
	Discard: '변경 취소',
	'Discard unsaved changes and start a new drawing?':
		'저장하지 않은 변경 내용을 버리고 새 드로잉을 시작하시겠습니까?',
	'Discard unsaved changes and open another drawing?':
		'저장하지 않은 변경 내용을 버리고 다른 드로잉을 여시겠습니까?',
	'Discard unsaved changes and close this drawing?':
		'저장하지 않은 변경 내용을 버리고 이 드로잉을 닫으시겠습니까?',
	'Choose a DOCX, XLSX or PPTX file without macros, up to 16 MiB.':
		'매크로가 없고 16MiB 이하인 DOCX, XLSX 또는 PPTX 파일을 선택하세요.',
	'Document embedded as an icon.': '문서를 아이콘으로 포함했습니다.',
	'The document could not be embedded.': '문서를 포함할 수 없습니다.',
	'Embed a local Office document as an icon.': '로컬 Office 문서를 아이콘으로 포함합니다.',
	'Open a .vsdx file to insert an object.': '개체를 삽입하려면 .vsdx 파일을 여세요.',
	'Feedback is not collected by this viewer.': '이 뷰어는 피드백을 수집하지 않습니다.',
	'Ink strokes are not supported.': '잉크 스트로크는 지원되지 않습니다.',
	'Add-ons cannot run in this viewer.': '이 뷰어에서는 추가 기능을 실행할 수 없습니다.',
	'No SharePoint server is connected.': '연결된 SharePoint 서버가 없습니다.',
	'No support service is connected.': '연결된 지원 서비스가 없습니다.',
	'No thesaurus dictionary is bundled with this editor.':
		'이 편집기에는 동의어 사전이 함께 제공되지 않습니다.',
	'Rows are linked by dragging them from the External Data window; the linking wizard is not built yet.':
		'행은 외부 데이터 창에서 끌어서 연결합니다. 연결 마법사는 아직 구현되지 않았습니다.',
	'The viewer shows one drawing window.': '뷰어는 드로잉 창 하나를 표시합니다.',
	'Bottom Right': '오른쪽 아래',
	Bottom: '아래쪽',
	'Bottom Left': '왼쪽 아래',
	Right: '오른쪽',
	Left: '왼쪽',
	'Top Right': '오른쪽 위',
	Top: '위쪽',
	'Top Left': '왼쪽 위',
	Tight: '좁게',
	Half: '1/2',
	Full: '전체',
	touching: '접촉',
	More: '더 보기',
	File: '파일',
	'Collapse the ribbon': '리본 메뉴 축소',
	'{label}: not available yet. {reason}': '{label}: 아직 사용할 수 없습니다. {reason}',
	'Pattern {n}': '패턴 {n}',
	'{n} pt glow': '{n}pt 네온',
	'Glow: {n} pt; Accent color {m}': '네온: {n}pt, 강조색 {m}',
	'{n} Point': '{n}포인트',
	'Offset: {pos}': '오프셋: {pos}',
	'{size} Reflection, touching': '{size} 반사, 접촉',
	'{size} Reflection, {n} pt offset': '{size} 반사, {n}pt 오프셋',
	Undo: '실행 취소',
	Redo: '다시 실행',
	Page: '페이지',
	'Zoom In': '확대',
	'Zoom Out': '축소',
	Delete: '삭제',
	'Previous Result': '이전 결과',
	'Next Result': '다음 결과',
	Open: '열기',
	Options: '옵션',
	Share: '공유',
	'Style {n}': '스타일 {n}',
	'The page has {count} shapes, more than this viewer can open (it reads at most {limit} XML nodes per part).':
		'이 페이지에는 셰이프가 {count}개 있어 이 뷰어에서 열 수 있는 것보다 많습니다(파트당 최대 {limit}개의 XML 노드를 읽음).',
	'A part of this drawing has more than {limit} XML nodes, more than this viewer can open.':
		'이 드로잉의 한 파트에 XML 노드가 {limit}개를 초과하여 이 뷰어에서 열 수 있는 것보다 많습니다.',
	'This drawing has more than {limit} XML nodes in all, more than this viewer can open.':
		'이 드로잉에는 XML 노드가 모두 {limit}개를 초과하여 이 뷰어에서 열 수 있는 것보다 많습니다.',
	'This drawing would need more than {limit} MB of memory to open, more than this viewer allows.':
		'이 드로잉을 열려면 {limit}MB를 초과하는 메모리가 필요하여 이 뷰어의 허용 범위를 넘습니다.',
	'This {size} KB drawing would need more than {limit} MB of memory to open, far more than drawings of its size need.':
		'이 {size}KB 드로잉을 열려면 {limit}MB를 초과하는 메모리가 필요하며, 이는 같은 크기의 드로잉에 필요한 것보다 훨씬 많습니다.',
	'This drawing would need more than {limit} MB of memory to edit, more than this viewer allows.':
		'이 드로잉을 편집하려면 {limit}MB를 초과하는 메모리가 필요하여 이 뷰어의 허용 범위를 넘습니다.',
	'This {size} KB drawing would need more than {limit} MB of memory to edit, far more than drawings of its size need.':
		'이 {size}KB 드로잉을 편집하려면 {limit}MB를 초과하는 메모리가 필요하며, 이는 같은 크기의 드로잉에 필요한 것보다 훨씬 많습니다.',
	'This drawing is too large to edit here: its pages hold about {cells} ShapeSheet cells, more than the {limit} an edit can follow.':
		'이 드로잉은 너무 커서 여기에서 편집할 수 없습니다. 페이지에 약 {cells}개의 ShapeSheet 셀이 있어 편집에서 추적할 수 있는 {limit}개를 초과합니다.',
	'This drawing is too large to edit here: a page has {shapes} shapes, more than the {limit} that can be edited.':
		'이 드로잉은 너무 커서 여기에서 편집할 수 없습니다. 한 페이지에 셰이프가 {shapes}개 있어 편집할 수 있는 {limit}개를 초과합니다.',
	'This drawing is too large to edit here: an edit would need more than {limit} MB of memory.':
		'이 드로잉은 너무 커서 여기에서 편집할 수 없습니다. 편집에는 {limit}MB를 초과하는 메모리가 필요합니다.',
	'This drawing is too large to edit: an edit follows at most {limit} ShapeSheet cells.':
		'이 드로잉은 너무 커서 편집할 수 없습니다. 편집에서 추적할 수 있는 ShapeSheet 셀은 최대 {limit}개입니다.',
	'Some drawing content was omitted because it exceeds the safe rendering node limit.':
		'그릴 수 있는 요소 수의 안전 한도를 초과하여 드로잉 내용의 일부가 생략되었습니다.',
	'Text was omitted because it exceeded the safe layout complexity limit.':
		'레이아웃 복잡성의 안전 한도를 초과하여 텍스트가 생략되었습니다.',
	'Some text is drawn more simply than in Visio because the page has too much of it.':
		'페이지에 텍스트가 너무 많아 일부 텍스트가 Visio보다 단순하게 그려집니다.',
	'It opens read-only.': '읽기 전용으로 열립니다.',
	'Edit rejected': '편집이 거부됨',
	'A part of the app could not be loaded. Check the connection and try again, or save your work and reload the page.':
		'앱의 일부를 로드할 수 없습니다. 연결을 확인하고 다시 시도하거나 작업을 저장한 다음 페이지를 다시 로드하세요.',
	'The text you type next takes this format.': '다음에 입력하는 텍스트에 이 서식이 적용됩니다.',
	'This change took too long and was stopped. The drawing is unchanged.':
		'이 변경은 시간이 너무 오래 걸려 중지되었습니다. 드로잉은 변경되지 않았습니다.',
	'With this change the drawing would be too large to edit here. It is unchanged.':
		'이 변경을 적용하면 드로잉이 너무 커서 여기에서 편집할 수 없게 됩니다. 드로잉은 변경되지 않았습니다.',
	'With this change a page would have more than the {limit} shapes that can be edited here. The drawing is unchanged.':
		'이 변경을 적용하면 한 페이지의 셰이프가 여기에서 편집할 수 있는 {limit}개를 초과합니다. 드로잉은 변경되지 않았습니다.',
	'The text you typed is kept: edit the text of its shape again to get it back.':
		'입력한 텍스트는 보관되어 있습니다. 해당 셰이프의 텍스트를 다시 편집하면 돌아옵니다.',
	'The text was pasted without its formats.': '텍스트를 서식 없이 붙여넣었습니다.',
	'The text was saved without the format chosen while typing.':
		'입력 중에 선택한 서식 없이 텍스트를 저장했습니다.',
	'Select one shape.': '셰이프를 하나 선택하세요.',
	'The shape has no text.': '셰이프에 텍스트가 없습니다.',
	'Protect Document protects the masters of this drawing.':
		'문서 보호가 이 드로잉의 마스터 셰이프를 보호합니다.',
	'Protect Document protects the background pages of this drawing.':
		'문서 보호가 이 드로잉의 배경 페이지를 보호합니다.',
	'Protect Document keeps this shape from being selected.':
		'문서 보호로 인해 이 셰이프를 선택할 수 없습니다.',
	'The shape works this formatting out by formula, so it was not changed.':
		'이 셰이프는 수식으로 이 서식을 계산하므로 변경하지 않았습니다.',
};
