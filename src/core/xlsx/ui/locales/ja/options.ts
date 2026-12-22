// File > Options strings: the shared Office option strings plus Excel's Formulas, Data and Trust
// Center panes.
import { jaOptionStrings } from '../../../../i18n/option-strings-ja-ko';

export const options: Record<string, string> = {
	...jaOptionStrings,
	'Change options related to formula calculation, performance, and error handling.':
		'数式の計算、パフォーマンス、エラー処理に関するオプションを変更します。',
	'Calculation options': '計算方法の設定',
	'Working with formulas': '数式の処理',
	'R1C1 reference style': 'R1C1 参照形式',
	'Not available yet. Only A1 references are supported.':
		'まだ使用できません。A1 参照のみサポートされています。',
	'Choose how Excel reads text and CSV files.':
		'Excel がテキスト ファイルと CSV ファイルを読み取る方法を選択します。',
	'Automatic data conversion': '自動データ変換',
	'Turn off a conversion to keep matching values as text.':
		'変換をオフにすると、該当する値が文字列のまま保持されます。',
	'Remove leading zeros from numbers (00123)': '数値の先頭のゼロを削除する (00123)',
	'Convert numbers with more than 15 digits': '15 桁を超える数値を変換する',
	'Convert scientific notation (123E5)': '指数表記を変換する (123E5)',
	'Convert text such as JAN1 to dates': 'JAN1 などの文字列を日付に変換する',
	'Report conversions that change imported values': 'インポートした値を変更する変換を報告する',
	'CSV conversion warnings': 'CSV 変換の警告',
	'Showing {shown} of {count} conversion warnings.':
		'{count} 件の変換の警告のうち {shown} 件を表示しています。',
	'Import warnings': 'インポートの警告',
	// Trust Center (the wording of PowerPoint's, naming Excel).
	'Help keep your documents safe and secure.': 'ドキュメントの安全性とセキュリティを保護します。',
	'Security settings': 'セキュリティ設定',
	'These settings help keep the content you open safe. We recommend the defaults.':
		'これらの設定は、開いたコンテンツの安全性を保つのに役立ちます。既定の設定をお勧めします。',
	'Download fonts that are not installed or embedded (Google Fonts)':
		'インストールも埋め込みもされていないフォントをダウンロードする (Google Fonts)',
	'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Excel.':
		'オンの場合、不足しているフォントを取得するため、ブラウザーは fonts.googleapis.com と fonts.gstatic.com (または組織が設定したフォント サーバー) に接続します。オフの場合、インストール済み、埋め込み、または代替のフォントが使用されるため、改行位置が Excel と異なることがあります。',
	'This setting is managed by your organization': 'この設定は組織によって管理されています',
	// Advanced > Edit Custom Lists
	'Edit Custom Lists': 'ユーザー設定リストの編集',
	'Create lists for use in sorts and fill sequences.':
		'並べ替えや連続データの入力で使用するリストを作成します。',
	'Custom lists:': 'ユーザー設定リスト:',
	'List entries:': 'リストの項目:',
	'Press Enter to separate list entries.': '項目を区切るには、Enter キーを押します。',
	'NEW LIST': '新しいリスト',
	'Import list from cells:': 'リストの取り込み元範囲:',
	Import: 'インポート',
	'Enter at least one list entry.': '項目を少なくとも 1 つ入力してください。',
	'Enter a valid cell range such as A1:A5.': 'A1:A5 のような有効なセル範囲を入力してください。',
	'The selected range has no text or number entries to import.':
		'選択した範囲には、インポートできる文字列や数値の項目がありません。',
};
