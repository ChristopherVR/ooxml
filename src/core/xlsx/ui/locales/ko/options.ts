// File > Options strings: the shared Office option strings plus Excel's Formulas, Data and Trust
// Center panes.
import { koOptionStrings } from '../../../../i18n/option-strings-ja-ko';

export const options: Record<string, string> = {
	...koOptionStrings,
	'Change options related to formula calculation, performance, and error handling.':
		'수식 계산, 성능, 오류 처리와 관련된 옵션을 변경합니다.',
	'Calculation options': '계산 옵션',
	'Working with formulas': '수식 작업',
	'R1C1 reference style': 'R1C1 참조 스타일',
	'Not available yet. Only A1 references are supported.':
		'아직 사용할 수 없습니다. A1 참조만 지원됩니다.',
	'Choose how Excel reads text and CSV files.':
		'Excel이 텍스트 및 CSV 파일을 읽는 방식을 선택합니다.',
	'Automatic data conversion': '자동 데이터 변환',
	'Turn off a conversion to keep matching values as text.':
		'변환을 끄면 해당하는 값이 텍스트로 유지됩니다.',
	'Remove leading zeros from numbers (00123)': '숫자 앞의 0 제거(00123)',
	'Convert numbers with more than 15 digits': '15자리를 초과하는 숫자 변환',
	'Convert scientific notation (123E5)': '과학적 표기법 변환(123E5)',
	'Convert text such as JAN1 to dates': 'JAN1과 같은 텍스트를 날짜로 변환',
	'Report conversions that change imported values': '가져온 값을 변경하는 변환 보고',
	'CSV conversion warnings': 'CSV 변환 경고',
	'Showing {shown} of {count} conversion warnings.':
		'변환 경고 {count}개 중 {shown}개를 표시합니다.',
	'Import warnings': '가져오기 경고',
	// Trust Center (the wording of PowerPoint's, naming Excel).
	'Help keep your documents safe and secure.': '문서를 안전하게 보호합니다.',
	'Security settings': '보안 설정',
	'These settings help keep the content you open safe. We recommend the defaults.':
		'이 설정은 여는 콘텐츠를 안전하게 유지하는 데 도움이 됩니다. 기본값을 사용하는 것이 좋습니다.',
	'Download fonts that are not installed or embedded (Google Fonts)':
		'설치되거나 포함되지 않은 글꼴 다운로드(Google Fonts)',
	'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Excel.':
		'켜면 브라우저가 없는 글꼴을 가져오기 위해 fonts.googleapis.com 및 fonts.gstatic.com(또는 조직에서 설정한 글꼴 서버)에 연결합니다. 끄면 텍스트에 설치되었거나 포함되었거나 대체된 글꼴을 사용하므로 줄 바꿈이 Excel과 다를 수 있습니다.',
	'This setting is managed by your organization': '이 설정은 조직에서 관리합니다',
	// Advanced > Edit Custom Lists
	'Edit Custom Lists': '사용자 지정 목록 편집',
	'Create lists for use in sorts and fill sequences.':
		'정렬 및 채우기 순서에 사용할 목록을 만듭니다.',
	'Custom lists:': '사용자 지정 목록:',
	'List entries:': '목록 항목:',
	'Press Enter to separate list entries.': '목록 항목을 구분하려면 Enter 키를 누르세요.',
	'NEW LIST': '새 목록',
	'Import list from cells:': '셀에서 목록 가져오기:',
	Import: '가져오기',
	'Enter at least one list entry.': '목록 항목을 하나 이상 입력하세요.',
	'Enter a valid cell range such as A1:A5.': 'A1:A5와 같은 올바른 셀 범위를 입력하세요.',
	'The selected range has no text or number entries to import.':
		'선택한 범위에 가져올 텍스트나 숫자 항목이 없습니다.',
};
