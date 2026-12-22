// 核心以英文表述的通知和错误的简体中文版本。
import type { enCore } from '../en/core';

export const jaCore: Record<keyof typeof enCore, string> = {
	'core.callFull': '通話は満員です (参加者は最大 {max} 人)',
	'core.cameraUnavailable': 'カメラを利用できません',
	'core.cannotPin': 'このメッセージはピン留めできません',
	'core.cannotSaveFile': 'このファイルはチャネルに保存できません',
	'core.channelGone': 'このチャネルは使用できなくなりました',
	'core.channelGoneUploaded':
		'このチャネルは使用できなくなりました。アップロードしたファイルは共有されませんでした',
	'core.chatNotCreated': 'チャットを作成できませんでした',
	'core.chooseFiles': '1 ～ {max} 個のファイルを選択してください',
	'core.configureStorage': 'ファイルを共有する前にファイル ストレージを構成してください',
	'core.editNotApplied': '編集は適用されませんでした。下書きは保持されています',
	'core.fileGone': 'このファイルは使用できなくなりました',
	'core.fileNotUploaded': 'ファイルをアップロードできませんでした',
	'core.filesNotShared': 'ファイルを共有できませんでした',
	'core.invalidFileUrl': 'サーバーから無効なファイル URL が返されました',
	'core.linkFailed': 'リンクに失敗しました ({status})',
	'core.loadFailed': 'コンテンツを読み込めませんでした ({status})',
	'core.meetingInvalid': '会議にはタイトルと、開始より後の終了時刻が必要です (最長 24 時間)',
	'core.meetingUnavailable': 'この会議は使用できません',
	'core.openFailed': 'ファイルを開けませんでした',
	'core.organizerCancel': '会議をキャンセルできるのは開催者のみです',
	'core.organizerCancelOccurrence': '会議の 1 回分をキャンセルできるのは開催者のみです',
	'core.organizerChange': '会議を変更できるのは開催者のみです',
	'core.organizerChangeOccurrence': '会議の 1 回分を変更できるのは開催者のみです',
	'core.personUnavailable': 'このユーザーとはチャットできません',
	'core.pickPerson': '少なくとも 1 人を選択してください',
	'core.reattachDrafts':
		'送信する前に、下書きの見つからない添付ファイルを添付し直すか破棄してください',
	'core.sendCanceled': 'メッセージの送信をキャンセルしました。メッセージは下書きに保存されました。',
	'core.sendFailed': 'メッセージは送信されませんでした: {reason}。下書きに保存されました。',
	'core.streamingUnavailable': 'コンテンツのストリーミングは使用できません',
	'core.tooLarge': 'コンテンツが大きすぎてプレビューできません',
	'core.uploadFailed': 'アップロードに失敗しました ({status})',
	'core.workbookName': 'ブックの名前を入力してください',
};
