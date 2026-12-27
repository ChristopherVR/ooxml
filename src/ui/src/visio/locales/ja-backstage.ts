/**
 * Visio File backstage strings for the ja locale (pages, tiles, PDF options and reports),
 * keyed by the English text. Terms checked against Microsoft's published
 * Japanese terms, 2026-12-24 (docs/shared/japanese-korean-terms.md); not read by a native speaker.
 */
export const jaBackstage: Readonly<Record<string, string>> = {
	Info: '情報',
	New: '新規',
	Save: '保存',
	'Save As': '名前を付けて保存',
	Print: '印刷',
	Close: '閉じる',
	'Close {name}': '{name} を閉じる',
	Account: 'アカウント',
	'Documents stay in this browser; nothing is uploaded.':
		'文書はこのブラウザー内に残ります。何もアップロードされません。',
	'Recent drawings are not tracked. Documents stay in this browser; nothing is uploaded.':
		'最近使った図面は記録されません。文書はこのブラウザー内に残り、何もアップロードされません。',
	'Session name': 'セッション名',
	'Start sharing': '共有の開始',
	'Stop sharing': '共有の停止',
	'Share with people': 'ユーザーと共有',
	'Edit this drawing together with other windows of this browser. Open the same session name in another window to join.':
		'このブラウザーの他のウィンドウと一緒にこの図面を編集します。参加するには、別のウィンドウで同じセッション名を開いてください。',
	'The whole drawing is shared; when two people change it at once, the last change wins. Nothing leaves this device.':
		'図面全体が共有されます。2 人が同時に変更した場合は、後の変更が優先されます。このデバイスの外には何も送信されません。',
	'Edit this drawing together with other people. Everyone who joins the same session sees changes as they are made.':
		'この図面を他のユーザーと一緒に編集します。同じセッションに参加した全員が、変更をリアルタイムで確認できます。',
	'The whole drawing is shared; when two people change it at once, the last change wins.':
		'図面全体が共有されます。2 人が同時に変更した場合は、後の変更が優先されます。',
	'People in this session': 'このセッションのユーザー',
	'Product Information': '製品情報',
	'Visio viewer. No sign-in or subscription is used.':
		'Visio ビューアー。サインインやサブスクリプションは使用しません。',
	'Back to the drawing': '図面に戻る',
	'Current page': '現在のページ',
	'Page size': '用紙サイズ',
	Compatibility: '互換性',
	'Add Comment': 'コメントの追加',
	'Comment on the current page or selected shape.':
		'現在のページまたは選択した図形にコメントします。',
	Browse: '参照',
	'Open a Visio drawing or preview a .vsd, .vst or .vdx file from this device.':
		'このデバイスから Visio 図面を開くか、.vsd、.vst、.vdx ファイルをプレビューします。',
	'Download a copy': 'コピーをダウンロード',
	'Replace text in a .vsd copy': '.vsd コピー内のテキストを置換',
	'Select shapes with identical plain text. The replacement must have the same length.':
		'書式なしテキストが同一の図形を選択してください。置換後のテキストは同じ長さである必要があります。',
	'Only the downloaded copy changes. Some compressed records cannot fit the new text.':
		'変更されるのはダウンロードしたコピーのみです。圧縮されたレコードの中には、新しいテキストが収まらないものがあります。',
	'Save the drawing, with your edits, as a .vsdx file.':
		'編集内容を含めて、図面を .vsdx ファイルとして保存します。',
	'Export the current page as SVG': '現在のページを SVG としてエクスポート',
	'An approximate picture with compatibility notes.':
		'互換性に関する注意を含むおおよその画像です。',
	'Print the current page.': '現在のページを印刷します。',
	'Print preview of the current page': '現在のページの印刷プレビュー',
	'Open a drawing to print it.': '印刷するには図面を開いてください。',
	'Printer paper, page size, drawing scale and page properties.':
		'プリンター用紙、ページ サイズ、図面の縮尺、ページのプロパティ。',
	Email: '電子メール',
	'Send the drawing as an attachment.': '図面を添付ファイルとして送信します。',
	'Create PDF/XPS Document': 'PDF/XPS ドキュメントの作成',
	'A vector PDF with one page per chosen foreground page at the page size and selectable text. Gradients stay vector; only the blurred part of a shadow, glow, soft edge or reflection is a picture. Text uses standard fonts unless the host supplies fonts to embed. A page that cannot be drawn as vectors becomes a picture, and the report below says which. XPS is not offered.':
		'選択した前景ページごとに 1 ページずつ、ページ サイズどおりで、テキストを選択できるベクター PDF です。グラデーションはベクターのままで、影、光彩、ぼかし、反射のぼやけた部分のみが画像になります。埋め込むフォントをホストが提供しない限り、テキストには標準フォントが使用されます。ベクターとして描画できないページは画像になり、下のレポートにそのページが示されます。XPS は提供されません。',
	'Change File Type': 'ファイルの種類の変更',
	'Visio Drawing (*.vsdx)': 'Visio 図面 (*.vsdx)',
	'A copy of the drawing with your edits.': '編集内容を含む図面のコピーです。',
	'SVG (*.svg)': 'SVG (*.svg)',
	'The current page as an approximate vector picture.':
		'現在のページのおおよそのベクター画像です。',
	'PDF (*.pdf)': 'PDF (*.pdf)',
	'Every foreground page as vector shapes and selectable text.':
		'すべての前景ページをベクター図形と選択可能なテキストとして出力します。',
	'PNG picture (*.png)': 'PNG 画像 (*.png)',
	'The current page at 150 dpi.': '150 dpi の現在のページです。',
	'VSD, VSDM, VDX, stencil, template and XPS formats are not offered: they need conversions this viewer does not have.':
		'VSD、VSDM、VDX、ステンシル、テンプレート、XPS の各形式は提供されません。このビューアーにはない変換が必要です。',
	'Choose a Visio drawing': 'Visio 図面の選択',
	'Blank Drawing': '白紙の図面',
	'Start an empty drawing.': '空の図面を開始します。',
	'Basic Flowchart': '基本フローチャート',
	'A short process with a decision, using Basic Flowchart Shapes.':
		'基本フローチャート図形を使った、判断を含む短いプロセスです。',
	'A process across three horizontal swimlanes that stack and resize together.':
		'一緒に積み重なり、サイズが変わる 3 つの水平スイムレーンにまたがるプロセスです。',
	'Basic Organization Chart': '基本的な組織図',
	'A small reporting hierarchy joined by connectors.': 'コネクタで結ばれた小さな報告階層です。',
	'No drawing open': '図面が開かれていません',
	'Untitled drawing': '無題の図面',
	'Legacy VSD preview (read only)': '旧形式の VSD プレビュー (読み取り専用)',
	'Legacy VDX preview (read only)': '旧形式の VDX プレビュー (読み取り専用)',
	'Preview (read-only)': 'プレビュー (読み取り専用)',
	'Edited copy (not saved)': '編集したコピー (未保存)',
	Original: 'オリジナル',
	Saved: '保存済み',
	'{width} × {height} in': '{width} × {height} インチ',
	'{count} top-level': '最上位の図形 {count} 個',
	'One part of this drawing is shown approximately or not at all:':
		'この図面の 1 か所は、おおよその表示になるか、表示されません:',
	'{count} parts of this drawing are shown approximately or not at all:':
		'この図面の {count} か所は、おおよその表示になるか、表示されません:',
	'No compatibility notes.': '互換性に関する注意はありません。',
	'Wait for the current document operation.': '現在の文書の操作が完了するまでお待ちください。',
	'Legacy VSD drawings are read only here.': '旧形式の VSD 図面はここでは読み取り専用です。',
	'Legacy VDX drawings are read only here.': '旧形式の VDX 図面はここでは読み取り専用です。',
	'Open a .vsdx file to save a copy.': 'コピーを保存するには .vsdx ファイルを開いてください。',
	'Open a .vsdx file to change the page setup.':
		'ページ設定を変更するには .vsdx ファイルを開いてください。',
	'Downloaded a copy of the drawing.': '図面のコピーをダウンロードしました。',
	'Saved the drawing.': '図面を保存しました。',
	'Saving…': '保存しています…',
	'Saving… {percent}%': '保存しています… {percent}%',
	'Checking for changes…': '変更を確認しています…',
	'Getting the latest version… {percent}%': '最新バージョンを取得しています… {percent}%',
	'Getting the latest version…': '最新バージョンを取得しています…',
	'Combining edits…': '編集内容を統合しています…',
	'SVG export requested. This is an approximate snapshot.':
		'SVG のエクスポートを要求しました。これはおおよそのスナップショットです。',
	'Preparing the PDF...': 'PDF を準備しています...',
	'Preparing the SVG...': 'SVG を準備しています...',
	'Preparing to print...': '印刷の準備をしています...',
	'The file is ready, but the blur, sharpening or noise reduction of a picture is not in it.':
		'ファイルは作成されましたが、図のぼかし、シャープネス、またはノイズ除去は含まれていません。',
	'Preparing the PNG...': 'PNG を準備しています...',
	'PNG export requested. Pages are pictures of the approximate rendering.':
		'PNG のエクスポートを要求しました。ページはおおよその描画を画像にしたものです。',
	'PDF export requested.': 'PDF のエクスポートを要求しました。',
	'PDF export requested. {count} page(s) lost something; see the report on the Export page.':
		'PDF のエクスポートを要求しました。{count} ページで一部の内容が失われました。[エクスポート] ページのレポートを参照してください。',
	'Enter whole page numbers within the drawing, with From no greater than To.':
		'図面内の整数のページ番号を、[開始] が [終了] 以下になるように入力してください。',
	'PDF options': 'PDF オプション',
	'All pages': 'すべてのページ',
	'Page range': 'ページ指定',
	From: '開始',
	To: '終了',
	'{page}: drawn as vectors with selectable text.':
		'{page}: 選択可能なテキストを含むベクターとして描画しました。',
	'{page}: saved as a picture ({reason}).': '{page}: 画像として保存しました ({reason})。',
	'it cannot be drawn as vectors': 'ベクターとして描画できないため',
	'Fonts embedded: {fonts}.': '埋め込んだフォント: {fonts}。',
	'Fonts not embedded (not a format this export can embed, or the font licence forbids embedding): {fonts}.':
		'埋め込まなかったフォント (このエクスポートで埋め込める形式でないか、フォントのライセンスで埋め込みが禁止されています): {fonts}。',
	'PDF/A compliant': 'PDF/A に準拠',
	'For long-term archiving (ISO 19005-2). Every font is embedded, so a page whose text no supplied font covers is saved as a picture.':
		'長期保存用 (ISO 19005-2) です。すべてのフォントを埋め込むため、提供されたフォントで表せないテキストを含むページは画像として保存されます。',
	'Saved as PDF/A-2u (ISO 19005-2).': 'PDF/A-2u (ISO 19005-2) として保存しました。',
	'Not saved as PDF/A: a side of {page} is longer than 200 inches or shorter than 3 points.':
		'PDF/A として保存されていません: {page} の辺が 200 インチより長いか、3 ポイントより短くなっています。',
	'PDF/A needs every font embedded, and no supplied font covers all of its text':
		'PDF/A ではすべてのフォントの埋め込みが必要ですが、このページのテキスト全体を表せるフォントが提供されていないため',
	'its groups are nested deeper than PDF/A allows':
		'グループの入れ子が PDF/A で許可される深さを超えているため',
	'{page}: Text in {fonts} uses a supplied font instead, because PDF/A needs every font embedded.':
		'{page}: PDF/A ではすべてのフォントの埋め込みが必要なため、{fonts} のテキストには提供された別のフォントを使用しました。',
	'PDF export requested, but the file is not PDF/A; see the report on the Export page.':
		'PDF のエクスポートを要求しましたが、ファイルは PDF/A ではありません。[エクスポート] ページのレポートを参照してください。',
	'PDF created: {count} page(s)': 'PDF を作成しました: {count} ページ',
	'This device': 'このデバイス',
	Places: '場所',
	'Opened {name} read-only.': '{name} を読み取り専用で開きました。',
	'Connected services': '接続済みサービス',
	'Link your storage to open and save files from every app.':
		'ストレージをリンクすると、すべてのアプリからファイルを開いたり保存したりできます。',
	'Not connected': '未接続',
	Connect: '接続',
	Disconnect: '切断',
	'Managed by your organization': '組織によって管理されています',
	'Could not update {provider}. Try again.':
		'{provider} を更新できませんでした。もう一度お試しください。',
};
