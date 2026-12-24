// The Japanese and Korean File > Options strings (see ./option-strings-en.ts), apart from the other
// locales' so only `ooxml-core/i18n/japanese-korean` carries them. Terms checked against
// Microsoft's published Japanese and Korean terms, 2026-12-24
// (docs/shared/japanese-korean-terms.md); not read by a native speaker.
import type { OptionStrings } from './option-strings-en';

export const jaOptionStrings: OptionStrings = {
	General: '全般',
	Display: '表示',
	Formulas: '数式',
	Data: 'データ',
	Proofing: '文章校正',
	AutoCorrect: 'オートコレクト',
	Spelling: 'スペル チェック',
	'Check spelling as you type': '入力時にスペル チェックを行う',
	"Uses your browser's spell checker while you edit.":
		'編集中はブラウザーのスペル チェックを使用します。',
	'Correct common English typos': 'よくある英語の入力ミスを修正する',
	'Replace text shortcuts with symbols': '入力した文字列を記号に置き換える',
	'Replace straight quotes with smart quotes':
		'左右の区別がない引用符を、区別がある引用符に変更する',
	'Replace hyphens with dashes': 'ハイフンをダッシュに置き換える',
	'Replace fractions with fraction characters': '分数を分数文字に置き換える',
	'Start bulleted and numbered lists automatically': '箇条書きと段落番号を自動的に開始する',
	Save: '保存',
	Language: '言語',
	Accessibility: 'アクセシビリティ',
	Advanced: '詳細設定',
	'Customize Ribbon': 'リボンのユーザー設定',
	'Quick Access Toolbar': 'クイック アクセス ツール バー',
	'Add-ins': 'アドイン',
	'Trust Center': 'トラスト センター',
	OK: 'OK',
	Cancel: 'キャンセル',
	Close: '閉じる',
	Categories: '分類',
	'Reset all options': 'すべてのオプションをリセット',
	'General options for working with {product}.': '{product} の操作に関する一般的なオプションです。',
	'Change how {product} corrects and formats your text.':
		'{product} で文章を修正し、書式設定する方法を変更します。',
	'Customize how documents are saved.': 'ドキュメントの保存方法をカスタマイズします。',
	'Set the Office Language Preferences.': 'Office の言語設定を指定します。',
	'Make {product} easier to work with.': '{product} をより使いやすくします。',
	'Advanced options for working with {product}.': '{product} の操作に関する詳細オプションです。',
	'Customize the Ribbon and keyboard shortcuts.':
		'リボンとショートカット キーをカスタマイズします。',
	'Customize the Quick Access Toolbar.': 'クイック アクセス ツール バーをカスタマイズします。',
	'Toolbar appearance': 'ツール バーの外観',
	'Show Quick Access Toolbar': 'クイック アクセス ツール バーを表示する',
	'Toolbar position': 'ツール バーの位置',
	'Above the Ribbon': 'リボンの上',
	'Below the Ribbon': 'リボンの下',
	'Show command labels': 'コマンド ラベルを表示する',
	'Toolbar commands': 'ツール バーのコマンド',
	'Commands on the toolbar': 'ツール バー上のコマンド',
	Add: '追加',
	'Available commands': '使用できるコマンド',
	'Remove {command}': '{command} を削除',
	'Move {command} up': '{command} を上へ移動',
	'Move {command} down': '{command} を下へ移動',
	'No commands on the toolbar.': 'ツール バーにコマンドがありません。',
	'View and manage Microsoft Office Add-ins.': 'Microsoft Office アドインを表示して管理します。',
	'Help keep your documents safe and your computer secure and healthy.':
		'文書を安全に保ち、コンピューターを安全で正常な状態に維持できます。',
	'User Interface options': 'ユーザー インターフェイスのオプション',
	'Show Mini Toolbar on selection': '選択時にミニ ツール バーを表示する',
	'Enable Live Preview': 'リアルタイムのプレビュー表示機能を有効にする',
	'ScreenTip style': 'ヒントのスタイル',
	'Show feature descriptions in ScreenTips': 'ヒントに機能の説明を表示する',
	'Personalize your copy of Microsoft Office': 'Microsoft Office の個人用設定',
	'User name': 'ユーザー名',
	'Office Theme': 'Office テーマ',
	'Office display language': 'Office の表示言語',
	'Choose the language for menus, buttons and messages.':
		'メニュー、ボタン、メッセージの言語を選択します。',
	'Not available yet. Needs rich text formatting.':
		'まだ使用できません。リッチ テキスト書式が必要です。',
	'Not available yet. Styles are applied on click; hover previews are not drawn yet.':
		'まだ使用できません。スタイルはクリックすると適用されます。ポイント時のプレビューはまだ描画されません。',
	'Not available yet. ScreenTips always describe the command.':
		'まだ使用できません。ヒントには常にコマンドの説明が表示されます。',
	AutoRecover: '自動回復',
	'Save AutoRecover information': '自動回復用データを保存する',
	'Minutes between AutoRecover saves': '自動回復用データの保存間隔 (分)',
	'Keep a recovery copy of unsaved changes on this device. Reopen the same file to restore it.':
		'未保存の変更の回復用コピーをこのデバイスに保持します。同じファイルを開き直すと復元できます。',
	'Recover unsaved changes': '保存されていない変更の回復',
	'A copy of {name} with unsaved changes was kept on this device on {time}. Restore it?':
		'未保存の変更を含む {name} のコピーが、{time} にこのデバイスに保持されました。復元しますか?',
	'Keep for later': '後で使用するために保持',
	Discard: '破棄',
	Restore: '復元',
	'Restored {name}. Save to keep your changes.':
		'{name} を復元しました。変更を保持するには保存してください。',
	'Discarded the kept copy of {name}.': '保持していた {name} のコピーを破棄しました。',
	'The kept copy could not be restored.': '保持していたコピーを復元できませんでした。',
	'Reopen the file to restore the recovery copy.':
		'回復用コピーを復元するには、ファイルを開き直してください。',
	'Not available yet. There are no accessibility settings to change.':
		'まだ使用できません。変更できるアクセシビリティの設定はありません。',
	'Not available yet. The editing behaviour is fixed.':
		'まだ使用できません。編集の動作は固定されています。',
	'Not available yet. The ribbon layout is fixed.':
		'まだ使用できません。リボンのレイアウトは固定されています。',
	'Not available yet. The display language is fixed.':
		'まだ使用できません。表示言語は固定されています。',
};

export const koOptionStrings: OptionStrings = {
	General: '일반',
	Display: '표시',
	Formulas: '수식',
	Data: '데이터',
	Proofing: '언어 교정',
	AutoCorrect: '자동 고침',
	Spelling: '맞춤법 검사',
	'Check spelling as you type': '입력할 때 자동으로 맞춤법 검사',
	"Uses your browser's spell checker while you edit.":
		'편집하는 동안 브라우저의 맞춤법 검사기를 사용합니다.',
	'Correct common English typos': '흔한 영어 오타 수정',
	'Replace text shortcuts with symbols': '텍스트 바로 가기를 기호로 바꾸기',
	'Replace straight quotes with smart quotes': '곧은 따옴표를 둥근 따옴표로 바꾸기',
	'Replace hyphens with dashes': '하이픈을 대시로 바꾸기',
	'Replace fractions with fraction characters': '분수를 분수 문자로 바꾸기',
	'Start bulleted and numbered lists automatically': '글머리 기호 및 번호 매기기 목록 자동 시작',
	Save: '저장',
	Language: '언어',
	Accessibility: '접근성',
	Advanced: '고급',
	'Customize Ribbon': '리본 메뉴 사용자 지정',
	'Quick Access Toolbar': '빠른 실행 도구 모음',
	'Add-ins': '추가 기능',
	'Trust Center': '보안 센터',
	OK: '확인',
	Cancel: '취소',
	Close: '닫기',
	Categories: '항목',
	'Reset all options': '모든 옵션 다시 설정',
	'General options for working with {product}.': '{product} 작업에 대한 일반 옵션입니다.',
	'Change how {product} corrects and formats your text.':
		'{product}에서 텍스트를 고치고 서식을 지정하는 방법을 변경합니다.',
	'Customize how documents are saved.': '문서를 저장하는 방법을 사용자 지정합니다.',
	'Set the Office Language Preferences.': 'Office 언어 기본 설정을 지정합니다.',
	'Make {product} easier to work with.': '{product}을(를) 더 쉽게 사용할 수 있도록 합니다.',
	'Advanced options for working with {product}.': '{product} 작업에 대한 고급 옵션입니다.',
	'Customize the Ribbon and keyboard shortcuts.': '리본 메뉴와 바로 가기 키를 사용자 지정합니다.',
	'Customize the Quick Access Toolbar.': '빠른 실행 도구 모음을 사용자 지정합니다.',
	'Toolbar appearance': '도구 모음 모양',
	'Show Quick Access Toolbar': '빠른 실행 도구 모음 표시',
	'Toolbar position': '도구 모음 위치',
	'Above the Ribbon': '리본 메뉴 위',
	'Below the Ribbon': '리본 메뉴 아래',
	'Show command labels': '명령 레이블 표시',
	'Toolbar commands': '도구 모음 명령',
	'Commands on the toolbar': '도구 모음의 명령',
	Add: '추가',
	'Available commands': '사용 가능한 명령',
	'Remove {command}': '{command} 제거',
	'Move {command} up': '{command} 위로 이동',
	'Move {command} down': '{command} 아래로 이동',
	'No commands on the toolbar.': '도구 모음에 명령이 없습니다.',
	'View and manage Microsoft Office Add-ins.': 'Microsoft Office 추가 기능을 보고 관리합니다.',
	'Help keep your documents safe and your computer secure and healthy.':
		'문서를 안전하게 유지하고 컴퓨터를 안전하고 정상적인 상태로 유지하는 데 도움이 됩니다.',
	'User Interface options': '사용자 인터페이스 옵션',
	'Show Mini Toolbar on selection': '선택 시 미니 도구 모음 표시',
	'Enable Live Preview': '실시간 미리 보기 사용',
	'ScreenTip style': '화면 설명 스타일',
	'Show feature descriptions in ScreenTips': '화면 설명에 기능 설명 표시',
	'Personalize your copy of Microsoft Office': 'Microsoft Office 개인 설정',
	'User name': '사용자 이름',
	'Office Theme': 'Office 테마',
	'Office display language': 'Office 표시 언어',
	'Choose the language for menus, buttons and messages.': '메뉴, 단추, 메시지의 언어를 선택합니다.',
	'Not available yet. Needs rich text formatting.':
		'아직 사용할 수 없습니다. 서식 있는 텍스트가 필요합니다.',
	'Not available yet. Styles are applied on click; hover previews are not drawn yet.':
		'아직 사용할 수 없습니다. 스타일은 클릭하면 적용되며, 마우스를 올렸을 때의 미리 보기는 아직 표시되지 않습니다.',
	'Not available yet. ScreenTips always describe the command.':
		'아직 사용할 수 없습니다. 화면 설명은 항상 명령을 설명합니다.',
	AutoRecover: '자동 복구',
	'Save AutoRecover information': '자동 복구 정보 저장',
	'Minutes between AutoRecover saves': '자동 복구 저장 간격(분)',
	'Keep a recovery copy of unsaved changes on this device. Reopen the same file to restore it.':
		'저장되지 않은 변경 내용의 복구용 복사본을 이 장치에 보관합니다. 같은 파일을 다시 열면 복원할 수 있습니다.',
	'Recover unsaved changes': '저장되지 않은 변경 내용 복구',
	'A copy of {name} with unsaved changes was kept on this device on {time}. Restore it?':
		'저장되지 않은 변경 내용이 있는 {name}의 복사본이 {time}에 이 장치에 보관되었습니다. 복원하시겠습니까?',
	'Keep for later': '나중을 위해 보관',
	Discard: '변경 취소',
	Restore: '복원',
	'Restored {name}. Save to keep your changes.':
		'{name}을(를) 복원했습니다. 변경 내용을 유지하려면 저장하세요.',
	'Discarded the kept copy of {name}.': '보관된 {name}의 복사본을 삭제했습니다.',
	'The kept copy could not be restored.': '보관된 복사본을 복원할 수 없습니다.',
	'Reopen the file to restore the recovery copy.': '복구용 복사본을 복원하려면 파일을 다시 여세요.',
	'Not available yet. There are no accessibility settings to change.':
		'아직 사용할 수 없습니다. 변경할 수 있는 접근성 설정이 없습니다.',
	'Not available yet. The editing behaviour is fixed.':
		'아직 사용할 수 없습니다. 편집 동작은 고정되어 있습니다.',
	'Not available yet. The ribbon layout is fixed.':
		'아직 사용할 수 없습니다. 리본 메뉴 레이아웃은 고정되어 있습니다.',
	'Not available yet. The display language is fixed.':
		'아직 사용할 수 없습니다. 표시 언어는 고정되어 있습니다.',
};
