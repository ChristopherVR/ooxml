/**
 * Visio File backstage strings for the ko locale (pages, tiles, PDF options and reports),
 * keyed by the English text. Terms checked against Microsoft's published
 * Korean terms, 2026-12-24 (docs/shared/japanese-korean-terms.md); not read by a native speaker.
 */
export const koBackstage: Readonly<Record<string, string>> = {
	Info: '정보',
	New: '새로 만들기',
	Save: '저장',
	'Save As': '다른 이름으로 저장',
	Print: '인쇄',
	Close: '닫기',
	'Close {name}': '{name} 닫기',
	Account: '계정',
	'Documents stay in this browser; nothing is uploaded.':
		'문서는 이 브라우저에 유지되며 아무것도 업로드되지 않습니다.',
	'Recent drawings are not tracked. Documents stay in this browser; nothing is uploaded.':
		'최근에 사용한 드로잉은 기록되지 않습니다. 문서는 이 브라우저에 유지되며 아무것도 업로드되지 않습니다.',
	'Session name': '세션 이름',
	'Start sharing': '공유 시작',
	'Stop sharing': '공유 중지',
	'Share with people': '사람들과 공유',
	'Edit this drawing together with other windows of this browser. Open the same session name in another window to join.':
		'이 브라우저의 다른 창과 함께 이 드로잉을 편집합니다. 참가하려면 다른 창에서 같은 세션 이름을 여세요.',
	'The whole drawing is shared; when two people change it at once, the last change wins. Nothing leaves this device.':
		'전체 드로잉이 공유됩니다. 두 사람이 동시에 변경하면 마지막 변경 내용이 적용됩니다. 어떤 것도 이 장치를 벗어나지 않습니다.',
	'Edit this drawing together with other people. Everyone who joins the same session sees changes as they are made.':
		'다른 사람과 함께 이 드로잉을 편집합니다. 같은 세션에 참가한 모든 사람은 변경 내용을 실시간으로 볼 수 있습니다.',
	'The whole drawing is shared; when two people change it at once, the last change wins.':
		'전체 드로잉이 공유됩니다. 두 사람이 동시에 변경하면 마지막 변경 내용이 적용됩니다.',
	'People in this session': '이 세션의 사용자',
	'Product Information': '제품 정보',
	'Visio viewer. No sign-in or subscription is used.':
		'Visio 뷰어. 로그인이나 구독을 사용하지 않습니다.',
	'Back to the drawing': '드로잉으로 돌아가기',
	'Current page': '현재 페이지',
	'Page size': '페이지 크기',
	Compatibility: '호환성',
	'Add Comment': '메모 추가',
	'Comment on the current page or selected shape.':
		'현재 페이지 또는 선택한 셰이프에 메모를 답니다.',
	Browse: '찾아보기',
	'Open a Visio drawing or preview a .vsd, .vst or .vdx file from this device.':
		'이 장치에서 Visio 드로잉을 열거나 .vsd, .vst 또는 .vdx 파일을 미리 봅니다.',
	'Download a copy': '복사본 다운로드',
	'Replace text in a .vsd copy': '.vsd 복사본의 텍스트 바꾸기',
	'Select shapes with identical plain text. The replacement must have the same length.':
		'일반 텍스트가 동일한 셰이프를 선택하세요. 바꿀 텍스트는 길이가 같아야 합니다.',
	'Only the downloaded copy changes. Some compressed records cannot fit the new text.':
		'다운로드한 복사본만 변경됩니다. 일부 압축 레코드에는 새 텍스트가 들어갈 수 없습니다.',
	'Save the drawing, with your edits, as a .vsdx file.':
		'편집 내용을 포함하여 드로잉을 .vsdx 파일로 저장합니다.',
	'Export the current page as SVG': '현재 페이지를 SVG로 내보내기',
	'An approximate picture with compatibility notes.':
		'호환성 참고 사항이 포함된 근사 이미지입니다.',
	'Print the current page.': '현재 페이지를 인쇄합니다.',
	'Print preview of the current page': '현재 페이지의 인쇄 미리 보기',
	'Open a drawing to print it.': '인쇄하려면 드로잉을 여세요.',
	'Printer paper, page size, drawing scale and page properties.':
		'프린터 용지, 페이지 크기, 드로잉 배율 및 페이지 속성입니다.',
	Email: '전자 메일',
	'Send the drawing as an attachment.': '드로잉을 첨부 파일로 보냅니다.',
	'Create PDF/XPS Document': 'PDF/XPS 문서 만들기',
	'A vector PDF with one page per chosen foreground page at the page size and selectable text. Gradients stay vector; only the blurred part of a shadow, glow, soft edge or reflection is a picture. Text uses standard fonts unless the host supplies fonts to embed. A page that cannot be drawn as vectors becomes a picture, and the report below says which. XPS is not offered.':
		'선택한 전경 페이지마다 페이지 크기 그대로 한 페이지씩 만들며 텍스트를 선택할 수 있는 벡터 PDF입니다. 그라데이션은 벡터로 유지되고 그림자, 네온, 부드러운 가장자리, 반사의 흐린 부분만 그림이 됩니다. 호스트가 포함할 글꼴을 제공하지 않으면 텍스트에 표준 글꼴을 사용합니다. 벡터로 그릴 수 없는 페이지는 그림이 되며 아래 보고서에 해당 페이지가 표시됩니다. XPS는 제공되지 않습니다.',
	'Change File Type': '파일 형식 변경',
	'Visio Drawing (*.vsdx)': 'Visio 드로잉(*.vsdx)',
	'A copy of the drawing with your edits.': '편집 내용이 포함된 드로잉 복사본입니다.',
	'SVG (*.svg)': 'SVG(*.svg)',
	'The current page as an approximate vector picture.': '현재 페이지의 근사 벡터 그림입니다.',
	'PDF (*.pdf)': 'PDF(*.pdf)',
	'Every foreground page as vector shapes and selectable text.':
		'모든 전경 페이지를 벡터 셰이프와 선택 가능한 텍스트로 출력합니다.',
	'PNG picture (*.png)': 'PNG 그림(*.png)',
	'The current page at 150 dpi.': '150dpi의 현재 페이지입니다.',
	'VSD, VSDM, VDX, stencil, template and XPS formats are not offered: they need conversions this viewer does not have.':
		'VSD, VSDM, VDX, 스텐실, 서식 파일 및 XPS 형식은 제공되지 않습니다. 이 뷰어에 없는 변환 기능이 필요합니다.',
	'Choose a Visio drawing': 'Visio 드로잉 선택',
	'Blank Drawing': '빈 드로잉',
	'Start an empty drawing.': '빈 드로잉을 시작합니다.',
	'Basic Flowchart': '기본 순서도',
	'A short process with a decision, using Basic Flowchart Shapes.':
		'기본 순서도 셰이프를 사용한, 결정이 포함된 짧은 프로세스입니다.',
	'A process across three horizontal swimlanes that stack and resize together.':
		'함께 쌓이고 크기가 조정되는 가로 스윔레인 세 개에 걸친 프로세스입니다.',
	'Basic Organization Chart': '기본 조직도',
	'A small reporting hierarchy joined by connectors.': '연결선으로 연결된 작은 보고 체계입니다.',
	'No drawing open': '열린 드로잉 없음',
	'Untitled drawing': '제목 없는 드로잉',
	'Legacy VSD preview (read only)': '이전 형식 VSD 미리 보기(읽기 전용)',
	'Legacy VDX preview (read only)': '이전 형식 VDX 미리 보기(읽기 전용)',
	'Preview (read-only)': '미리 보기(읽기 전용)',
	'Edited copy (not saved)': '편집한 복사본(저장 안 됨)',
	Original: '원본',
	Saved: '저장됨',
	'{width} × {height} in': '{width} × {height}인치',
	'{count} top-level': '최상위 셰이프 {count}개',
	'One part of this drawing is shown approximately or not at all:':
		'이 드로잉의 한 부분은 근사치로 표시되거나 표시되지 않습니다.',
	'{count} parts of this drawing are shown approximately or not at all:':
		'이 드로잉의 {count}개 부분은 근사치로 표시되거나 표시되지 않습니다.',
	'No compatibility notes.': '호환성 참고 사항이 없습니다.',
	'Wait for the current document operation.': '현재 문서 작업이 끝날 때까지 기다리세요.',
	'Legacy VSD drawings are read only here.': '이전 형식 VSD 드로잉은 여기에서 읽기 전용입니다.',
	'Legacy VDX drawings are read only here.': '이전 형식 VDX 드로잉은 여기에서 읽기 전용입니다.',
	'Open a .vsdx file to save a copy.': '복사본을 저장하려면 .vsdx 파일을 여세요.',
	'Open a .vsdx file to change the page setup.': '페이지 설정을 변경하려면 .vsdx 파일을 여세요.',
	'Downloaded a copy of the drawing.': '드로잉 복사본을 다운로드했습니다.',
	'Saved the drawing.': '드로잉을 저장했습니다.',
	'Saving…': '저장하는 중…',
	'Saving… {percent}%': '저장하는 중… {percent}%',
	'Checking for changes…': '변경 내용 확인 중…',
	'Getting the latest version… {percent}%': '최신 버전을 가져오는 중… {percent}%',
	'Getting the latest version…': '최신 버전을 가져오는 중…',
	'Combining edits…': '편집 내용을 병합하는 중…',
	'SVG export requested. This is an approximate snapshot.':
		'SVG 내보내기를 요청했습니다. 근사 스냅숏입니다.',
	'Preparing the PDF...': 'PDF 준비 중...',
	'Preparing the SVG...': 'SVG 준비 중...',
	'Preparing to print...': '인쇄 준비 중...',
	'The file is ready, but the blur, sharpening or noise reduction of a picture is not in it.':
		'파일이 준비되었지만 그림의 흐림, 선명도 또는 노이즈 제거 효과는 포함되지 않았습니다.',
	'Preparing the PNG...': 'PNG 준비 중...',
	'PNG export requested. Pages are pictures of the approximate rendering.':
		'PNG 내보내기를 요청했습니다. 페이지는 근사 렌더링을 그림으로 만든 것입니다.',
	'PDF export requested.': 'PDF 내보내기를 요청했습니다.',
	'PDF export requested. {count} page(s) lost something; see the report on the Export page.':
		'PDF 내보내기를 요청했습니다. {count}개 페이지에서 일부 내용이 손실되었습니다. 내보내기 페이지의 보고서를 확인하세요.',
	'Enter whole page numbers within the drawing, with From no greater than To.':
		'드로잉 범위 안의 정수 페이지 번호를 입력하세요. 시작 값은 끝 값보다 클 수 없습니다.',
	'PDF options': 'PDF 옵션',
	'All pages': '모든 페이지',
	'Page range': '페이지 범위',
	From: '시작',
	To: '끝',
	'{page}: drawn as vectors with selectable text.':
		'{page}: 선택 가능한 텍스트가 있는 벡터로 그렸습니다.',
	'{page}: saved as a picture ({reason}).': '{page}: 그림으로 저장했습니다({reason}).',
	'it cannot be drawn as vectors': '벡터로 그릴 수 없음',
	'Fonts embedded: {fonts}.': '포함한 글꼴: {fonts}.',
	'Fonts not embedded (not a format this export can embed, or the font licence forbids embedding): {fonts}.':
		'포함하지 않은 글꼴(이 내보내기에서 포함할 수 있는 형식이 아니거나 글꼴 라이선스에서 포함을 금지함): {fonts}.',
	'PDF/A compliant': 'PDF/A 규격',
	'For long-term archiving (ISO 19005-2). Every font is embedded, so a page whose text no supplied font covers is saved as a picture.':
		'장기 보관용(ISO 19005-2)입니다. 모든 글꼴을 포함하므로, 제공된 글꼴로 표시할 수 없는 텍스트가 있는 페이지는 그림으로 저장됩니다.',
	'Saved as PDF/A-2u (ISO 19005-2).': 'PDF/A-2u(ISO 19005-2)로 저장했습니다.',
	'Not saved as PDF/A: a side of {page} is longer than 200 inches or shorter than 3 points.':
		'PDF/A로 저장하지 않았습니다: {page}의 한 변이 200인치보다 길거나 3포인트보다 짧습니다.',
	'PDF/A needs every font embedded, and no supplied font covers all of its text':
		'PDF/A에는 모든 글꼴을 포함해야 하지만, 제공된 글꼴 중 페이지의 텍스트를 모두 표시할 수 있는 글꼴이 없음',
	'its groups are nested deeper than PDF/A allows': '그룹이 PDF/A에서 허용하는 것보다 깊게 중첩됨',
	'{page}: Text in {fonts} uses a supplied font instead, because PDF/A needs every font embedded.':
		'{page}: PDF/A에는 모든 글꼴을 포함해야 하므로 {fonts} 텍스트에 제공된 다른 글꼴을 사용했습니다.',
	'PDF export requested, but the file is not PDF/A; see the report on the Export page.':
		'PDF 내보내기를 요청했지만 파일이 PDF/A가 아닙니다. 내보내기 페이지의 보고서를 참조하세요.',
	'PDF created: {count} page(s)': 'PDF 만듦: {count}페이지',
	'This device': '이 장치',
	Places: '위치',
	'Opened {name} read-only.': '{name}을(를) 읽기 전용으로 열었습니다.',
	'Connected services': '연결된 서비스',
	'Link your storage to open and save files from every app.':
		'저장소를 연결하여 모든 앱에서 파일을 열고 저장하세요.',
	'Not connected': '연결되지 않음',
	Connect: '연결',
	Disconnect: '연결 끊기',
	'Managed by your organization': '조직에서 관리함',
	'Could not update {provider}. Try again.':
		'{provider}을(를) 업데이트할 수 없습니다. 다시 시도하세요.',
};
