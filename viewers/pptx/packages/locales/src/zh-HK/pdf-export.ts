export const translations = {
	'pptx.compatibility.partSeparator': '；',
	'pptx.compatibility.details': '詳細資訊',
	'pptx.pdfExport.dialog.title': 'PDF 選項',
	'pptx.pdfExport.dialog.range': '範圍',
	'pptx.pdfExport.dialog.all': '全部',
	'pptx.pdfExport.dialog.current': '當前投影片',
	'pptx.pdfExport.dialog.customShow': '自訂放映',
	'pptx.pdfExport.dialog.customShowEmpty': '此自訂放映沒有可供匯出的可見投影片。',
	'pptx.pdfExport.dialog.slides': '投影片',
	'pptx.pdfExport.dialog.from': '從：',
	'pptx.pdfExport.dialog.to': '到：',
	'pptx.pdfExport.dialog.includeHidden': '包括隱藏的投影片',
	'pptx.pdfExport.dialog.export': '匯出',
	'pptx.pdfExport.dialog.rangeInvalid':
		'請輸入 1 到 {{count}} 之間的投影片編號，且起始編號不大於結束編號。',
	'pptx.pdfExport.dialog.rangeEmpty':
		'此範圍內沒有可匯出的投影片。請包括隱藏的投影片或選擇其他投影片。',
	'pptx.pdfExport.summary.message': 'PDF 已儲存，但有近似處理：{{parts}}。',
	'pptx.pdfExport.summary.pictures.one': '1 個元素已儲存為圖片',
	'pptx.pdfExport.summary.pictures.other': '{{count}} 個元素已儲存為圖片',
	'pptx.pdfExport.summary.slidesAsPictures.one': '1 張投影片已儲存為單張圖片',
	'pptx.pdfExport.summary.slidesAsPictures.other': '{{count}} 張投影片已分別儲存為單張圖片',
	'pptx.pdfExport.summary.fonts.one': '1 種字體已被替換',
	'pptx.pdfExport.summary.fonts.other': '{{count}} 種字體已被替換',
	'pptx.pdfExport.summary.omitted.one': '1 張投影片上的內容已省略',
	'pptx.pdfExport.summary.omitted.other': '{{count}} 張投影片上的內容已省略',
	'pptx.pdfExport.summary.simplified.one': '1 張投影片上的效果已簡化',
	'pptx.pdfExport.summary.simplified.other': '{{count}} 張投影片上的效果已簡化',
	'pptx.pdfExport.diagnostic.filterAsPicture': '柔化邊緣、模糊、發光和其他濾鏡效果繪製為圖片。',
	'pptx.pdfExport.diagnostic.blendAsPicture': '混合模式和蒙版繪製為圖片。',
	'pptx.pdfExport.diagnostic.threeDAsPicture': '三維旋轉和透視繪製為圖片。',
	'pptx.pdfExport.diagnostic.mediaAsPicture': '影片、三維模型和畫布繪圖繪製為其當前幀的圖片。',
	'pptx.pdfExport.diagnostic.textShadowAsPicture': '文字陰影繪製為可搜尋文字下方的圖片。',
	'pptx.pdfExport.diagnostic.svgAsPicture': '此匯出無法寫為矢量圖形的繪圖將繪製為圖片。',
	'pptx.pdfExport.diagnostic.fillTextAsPicture': '使用漸變或圖片填充的文字繪製為圖片。',
	'pptx.pdfExport.diagnostic.boxFillAsPicture':
		'此匯出無法寫為矢量圖形的填充（圖案、圖片平鋪、徑向漸變和半透明漸變）繪製為圖片。',
	'pptx.pdfExport.diagnostic.borderAsPicture':
		'實線、虛線或點線以外樣式的邊框，或圓角框上各邊不同的邊框，繪製為圖片。',
	'pptx.pdfExport.diagnostic.shadowAsPicture': '陰影繪製為圖片。',
	'pptx.pdfExport.diagnostic.verticalTextAsPicture': '竪排文字繪製為圖片。',
	'pptx.pdfExport.diagnostic.textColourAsPicture': '使用此匯出無法寫入的顏色的文字繪製為圖片。',
	'pptx.pdfExport.diagnostic.complexScriptAsPicture':
		'從右到左的文字以及連接或組合字符的文字繪製為圖片，其上覆蓋可搜尋文字。',
	'pptx.pdfExport.diagnostic.noFontTextAsPicture':
		'檔案中沒有任何字體可以顯示的字符（例如簡報未嵌入中文、日文或韓文字體時）繪製為圖片，其上覆蓋可搜尋文字。',
	'pptx.pdfExport.diagnostic.slideTooMuchText':
		'某張投影片的文字超出此匯出可讀取的數量，因此繪製為一張圖片。',
	'pptx.pdfExport.diagnostic.slideTooManyEffects':
		'某張投影片的效果過多，無法分別繪製，因此繪製為一張圖片。',
	'pptx.pdfExport.diagnostic.slideNotCaptured': '某張投影片無法捕獲，保留為空白。',
	'pptx.pdfExport.diagnostic.backgroundPictureMissing': '某張背景圖片無法讀取，已省略。',
	'pptx.pdfExport.diagnostic.pictureMissing': '某張圖片無法讀取，已省略。',
	'pptx.pdfExport.diagnostic.effectMissing': '某個效果無法捕獲為圖片，已省略。',
	'pptx.pdfExport.diagnostic.drawingPartMissing': '繪圖的一部分無法寫為矢量圖形，已省略。',
	'pptx.pdfExport.diagnostic.unsearchableText':
		'部分文字使用了任何可用字體都不包含的字符，因此已省略。',
	'pptx.pdfExport.diagnostic.fontStandard':
		'“{{family}}”中的文字使用標準 PDF 字體（{{substitute}}），因為字體檔案無法嵌入；位置與投影片一致，字形有所不同。',
	'pptx.pdfExport.diagnostic.fontStandardDefaultFamily':
		'預設字體中的文字使用標準 PDF 字體（{{substitute}}），因為字體檔案無法嵌入；位置與投影片一致，字形有所不同。',
	'pptx.pdfExport.diagnostic.fontSubstituted': '“{{family}}”中的文字改用嵌入字體“{{substitute}}”。',
	'pptx.pdfExport.diagnostic.fontSubstitutedDefaultFamily':
		'預設字體中的文字改用嵌入字體“{{substitute}}”。',
	'pptx.pdfExport.diagnostic.searchableText': '圖片中的文字作為不可見文字保持可搜尋。',
	'pptx.pdfExport.diagnostic.groupOpacity': '組的透明度分別應用於組中的每個對象。',
	'pptx.pdfExport.diagnostic.gradientOpacityAveraged':
		'漸變透明度取平均值：PDF 著色只有一個不透明度。',
	'pptx.pdfExport.diagnostic.gradientSpreadApproximated': '重復和反射漸變繪製為單個漸變。',
	'pptx.pdfExport.diagnostic.gradientFlatFill': '沒有可用區域的漸變繪製為一種純色（中間色標）。',
	'pptx.pdfExport.diagnostic.gradientOutlineFlat': '漸變輪廓繪製為一種純色（中間色標）。',
	'pptx.pdfExport.diagnostic.shadowBlurDropped': '不應用陰影模糊：陰影以硬邊繪製。',
	'pptx.pdfExport.diagnostic.glowApproximated': '發光以半強度的硬邊光暈近似表示（無模糊）。',
	'pptx.pdfExport.diagnostic.reflectionDropped': '不繪製映像和蒙版形狀。',
	'pptx.pdfExport.diagnostic.bevelDropped': '不繪製稜台輪廓和光照。',
	'pptx.pdfExport.diagnostic.groupPerspectiveAffine': '透視旋轉組中的子對象使用投影的仿射近似。',
	'pptx.pdfExport.diagnostic.solid3dFlat':
		'透視和拉伸根據投影輪廓以平面著色繪製；文字和圖片使用投影的仿射近似。',
	'pptx.pdfExport.diagnostic.perspectiveParallel': '三維旋轉以無透視的平行投影繪製。',
	'pptx.pdfExport.diagnostic.filterDropped': '不應用模糊和柔化邊緣濾鏡。',
} as const;
