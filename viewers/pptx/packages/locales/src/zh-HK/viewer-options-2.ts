export const translations = {
	'pptx.options.addIns.mtxDecompressor': 'MicroType Express 字體解壓縮器',
	'pptx.options.addIns.mtxDecompressorDescription': '解壓縮嵌入的 MicroType Express 字體。',
	'pptx.options.addIns.collaboration': '實時協作',
	'pptx.options.addIns.collaborationDescription': '基於 CRDT 的共同編輯、在線狀態和同步中繼支持。',
	'pptx.options.addIns.locales': '語言包',
	'pptx.options.addIns.localesDescription': '為查看器界面提供更多顯示語言。',
	'pptx.options.trust.label': '信任中心',
	'pptx.options.trust.description': '幫助確保您的文件安全可靠。',
	'pptx.options.trust.settingsTitle': '安全設定',
	'pptx.options.trust.settingsDescription':
		'這些設定有助於確保您開啟的內容安全。我們建議使用預設值。',
	'pptx.options.trust.protectedView': '在受保護的視圖中開啟簡報',
	'pptx.options.trust.protectedViewInfo': '檔案以唯讀方式開啟；使用啓用編輯進行更改。',
	'pptx.options.trust.allowExternalContent': '允許外部內容（遠程圖像和媒體）',
	'pptx.options.trust.allowExternalContentInfo':
		'關閉時（預設設定，與 PowerPoint 相同）不下載連結的圖片和媒體；每個簡報都會顯示安全欄，可選擇“啓用內容”。',
	'pptx.options.trust.allowFontDownloads': '下載未安裝或未嵌入的字體（Google Fonts）',
	'pptx.options.trust.allowFontDownloadsInfo':
		'開啓時，瀏覽器會連接 fonts.googleapis.com 和 fonts.gstatic.com（或貴組織設定的字體伺服器）以獲取缺少的字體。關閉時，文字使用已安裝、已嵌入或替代字體，因此換行可能與 PowerPoint 不同。',
	'pptx.options.trust.confirmHyperlinks': '開啟外部超連結之前確認',
} as const;
