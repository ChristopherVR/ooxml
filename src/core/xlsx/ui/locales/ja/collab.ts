// Sharing and co-editing strings (File > Share, the title bar's Share button and the
// connection notices). English key -> ja text.
import { collabStrings } from '../../../../i18n/collab-strings';

export const collab: Record<string, string> = {
	// Refusals and left-out content, shared by every product.
	...collabStrings['ja'],
	Share: '共有',
	'Session name': 'セッション名',
	'Start sharing': '共有の開始',
	'Stop sharing': '共有の停止',
	'Share with people': 'ユーザーと共有',
	'People in this session': 'このセッションのユーザー',
	'Session: {room}': 'セッション: {room}',
	'Not sharing.': '共有していません。',
	'Connecting...': '接続しています...',
	'Connected.': '接続しました。',
	'Joining the session...': 'セッションに参加しています...',
	'Disconnected. Changes are kept and sent when the connection returns.':
		'切断されました。変更は保持され、接続が回復すると送信されます。',
	'The connection failed. Changes are kept and sent when the connection returns.':
		'接続に失敗しました。変更は保持され、接続が回復すると送信されます。',
	'Edit this workbook together with other people. Everyone who joins the same session sees changes as they are made.':
		'このブックを他のユーザーと一緒に編集します。同じセッションに参加した全員に、変更がリアルタイムで表示されます。',
	'Cell values, formulas, formats, sheets, rows, columns, merges and names are shared. Charts, pictures, comments, conditional formats, data validation, tables and page setup stay in this window.':
		'セルの値、数式、書式、シート、行、列、結合セル、名前は共有されます。グラフ、図、コメント、条件付き書式、データの入力規則、テーブル、ページ設定は、このウィンドウ内にのみ残ります。',
	'Without a server set by the page, a session connects only windows and tabs of this browser. Nothing is uploaded.':
		'ページでサーバーが設定されていない場合、セッションはこのブラウザーのウィンドウとタブのみを接続します。何もアップロードされません。',
	'Reconnected. Changes made while offline were sent.':
		'再接続しました。オフライン中の変更を送信しました。',
	'Connection lost. Keep working; your changes are sent when it returns.':
		'接続が切れました。作業を続けてください。接続が回復すると変更が送信されます。',
	'Sharing stopped because another workbook was opened.':
		'別のブックを開いたため、共有を停止しました。',
	'Open or create a workbook before sharing it.': '共有する前に、ブックを開くか作成してください。',
	'Use 1 to 128 letters, digits, hyphens or underscores for the room name.':
		'ルーム名には、1 から 128 文字の英字、数字、ハイフン、アンダースコアを使用してください。',
	'This browser cannot share between windows; pass a server URL.':
		'このブラウザーはウィンドウ間の共有ができません。サーバー URL を指定してください。',
	'Stop the current collaboration session first.':
		'先に現在の共同作業セッションを停止してください。',
};
