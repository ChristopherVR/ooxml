// Sharing and co-editing strings (File > Share, the title bar's Share button and the
// connection notices). English key -> ko text.
import { collabStrings } from '../../../../i18n/collab-strings';

export const collab: Record<string, string> = {
	// Refusals and left-out content, shared by every product.
	...collabStrings['ko'],
	Share: '공유',
	'Session name': '세션 이름',
	'Start sharing': '공유 시작',
	'Stop sharing': '공유 중지',
	'Share with people': '사람들과 공유',
	'People in this session': '이 세션의 사용자',
	'Session: {room}': '세션: {room}',
	'Not sharing.': '공유하고 있지 않습니다.',
	'Connecting...': '연결 중...',
	'Connected.': '연결되었습니다.',
	'Joining the session...': '세션에 참가하는 중...',
	'Disconnected. Changes are kept and sent when the connection returns.':
		'연결이 끊겼습니다. 변경 내용은 보관되며 연결이 복구되면 전송됩니다.',
	'The connection failed. Changes are kept and sent when the connection returns.':
		'연결하지 못했습니다. 변경 내용은 보관되며 연결이 복구되면 전송됩니다.',
	'Edit this workbook together with other people. Everyone who joins the same session sees changes as they are made.':
		'이 통합 문서를 다른 사람들과 함께 편집합니다. 같은 세션에 참가한 모든 사람은 변경 내용을 바로 볼 수 있습니다.',
	'Cell values, formulas, formats, sheets, rows, columns, merges and names are shared. Charts, pictures, comments, conditional formats, data validation, tables and page setup stay in this window.':
		'셀 값, 수식, 서식, 시트, 행, 열, 병합, 이름이 공유됩니다. 차트, 그림, 메모, 조건부 서식, 데이터 유효성 검사, 표, 페이지 설정은 이 창에만 남습니다.',
	'Without a server set by the page, a session connects only windows and tabs of this browser. Nothing is uploaded.':
		'페이지에서 서버를 설정하지 않으면 세션은 이 브라우저의 창과 탭만 연결합니다. 아무것도 업로드되지 않습니다.',
	'Reconnected. Changes made while offline were sent.':
		'다시 연결되었습니다. 오프라인 상태에서 변경한 내용을 전송했습니다.',
	'Connection lost. Keep working; your changes are sent when it returns.':
		'연결이 끊겼습니다. 계속 작업하세요. 연결이 복구되면 변경 내용이 전송됩니다.',
	'Sharing stopped because another workbook was opened.':
		'다른 통합 문서를 열었으므로 공유가 중지되었습니다.',
	'Open or create a workbook before sharing it.': '공유하기 전에 통합 문서를 열거나 만드세요.',
	'Use 1 to 128 letters, digits, hyphens or underscores for the room name.':
		'방 이름에는 1~128자의 문자, 숫자, 하이픈 또는 밑줄을 사용하세요.',
	'This browser cannot share between windows; pass a server URL.':
		'이 브라우저는 창 간 공유를 할 수 없습니다. 서버 URL을 지정하세요.',
	'Stop the current collaboration session first.': '먼저 현재 공동 작업 세션을 중지하세요.',
};
