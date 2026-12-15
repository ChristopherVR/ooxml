import { CHART_FORMAT_STRINGS, prefixChartFormatStrings } from 'ooxml-ui/chart-format-locales';

/** Chart Format contextual tab and chart Format task panes. */
export const translations: Record<string, string> = {
	// The shared pane's captions, from its own dictionary in ooxml-ui.
	...prefixChartFormatStrings(CHART_FORMAT_STRINGS['zh-HK'], 'pptx.'),
	'pptx.ribbon.tab.chartFormat': '圖表格式',
	'pptx.ribbon.groupCurrentSelection': '當前所選內容',
	'pptx.chartFormat.chartElements': '圖表元素',
	'pptx.chartFormat.formatSelection': '設定所選內容格式',
	'pptx.chartFormat.resetToMatchStyle': '重設以匹配樣式',
	'pptx.contextMenu.formatChartArea': '設定圖表區格式...',
	'pptx.contextMenu.formatPlotArea': '設定繪圖區格式...',
	'pptx.contextMenu.formatChartTitle': '設定圖表標題格式...',
	'pptx.contextMenu.formatLegend': '設定圖例格式...',
	'pptx.contextMenu.formatAxis': '設定坐標軸格式...',
	'pptx.contextMenu.formatGridlines': '設定網格線格式...',
	'pptx.contextMenu.formatDataSeries': '設定數據系列格式...',
	'pptx.contextMenu.formatDataLabels': '設定數據標籤格式...',
};
