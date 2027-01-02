// The elements of an extended chart (`cx:chartSpace`) that a room carries, in the notation of
// `shape-grammar.ts` and without their prefix. The fills, lines and texts in them follow the rules of
// DrawingML there. What is not here stays with its peer: the workbook of a chart of another file,
// map outlines, colour mapping, format overrides, print settings, drawn shapes and extensions.
import { isReference } from './checks';

const NUMBER = /^-?(?:\d{1,20}(?:\.\d{0,20})?|\.\d{1,20})(?:e[+-]?\d{1,3})?$/i;

export const CHART_EX_TYPES: Readonly<Record<string, (value: string) => boolean>> = {
	n: (value) => NUMBER.test(value),
	N: (value) => value === 'auto' || NUMBER.test(value),
	c: (value) => /^\d{1,7}$/.test(value),
	// A range or a name of this workbook: nothing that another program would be asked for.
	R: isReference,
};

/** Elements that hold what a DrawingML element does. */
export const CHART_EX_LIKE = {
	spPr: 'spPr',
	txPr: 'txBody',
	rich: 'txBody',
	minColor: 'solidFill',
	midColor: 'solidFill',
	maxColor: 'solidFill',
};

const LABEL = 'numFmt spPr txPr visibility separator';
const PLACE = 'pos:w align:w overlay:b';

export const CHART_EX_RULES = `
chartSpace||chartData! chart! spPr txPr
chartData||data*
data|id:c|numDim/strDim*
numDim,strDim|type:w|f nf lvl*
f,nf|dir:row,col|#R
lvl|ptCount:c formatCode:t name:t|pt*
pt|idx:c|#t
v,separator||#t
chart||title plotArea! legend
title,unitsLabel|${PLACE}|tx spPr txPr
legend|${PLACE}|spPr txPr
tx||txData/rich
txData||f v
plotArea||plotAreaRegion! axis* spPr
plotAreaRegion||plotSurface series*
plotSurface,majorGridlines,minorGridlines||spPr
series|layoutId!:w hidden:b ownerIdx:c uniqueId:U formatIdx:c|tx spPr txPr valueColors valueColorPositions dataPt* dataLabels data dataId layoutPr axisId*
valueColors||minColor midColor maxColor
valueColorPositions|count:c|min mid max
min,mid,max||extremeValue/number/percent
extremeValue,aggregation,tickLabels|
number,percent,binSize,binCount|val!:n
dataPt|idx!:c|spPr
dataLabels|pos:w|${LABEL} dataLabel* dataLabelHidden*
dataLabel|idx!:c pos:w|${LABEL}
dataLabelHidden|idx!:c
numFmt|formatCode!:t sourceLinked:b
visibility|seriesName:b categoryName:b value:b connectorLines:b meanLine:b meanMarker:b nonoutliers:b outliers:b
dataId,axisId,idx|val!:c
layoutPr||parentLabelLayout regionLabelLayout visibility aggregation binning geography statistics subtotals
parentLabelLayout,regionLabelLayout|val!:w
binning|intervalClosed:l,r underflow:N overflow:N|binSize/binCount
geography|projectionType:w viewedRegionType:w cultureLanguage:L cultureRegion:w attribution:t
statistics|quartileMethod:w
subtotals||idx*
axis|id:c hidden:b|catScaling/valScaling title units majorGridlines minorGridlines majorTickMarks minorTickMarks tickLabels numFmt spPr txPr
catScaling|gapWidth:N
valScaling|max:N min:N majorUnit:N minorUnit:N
units|unit:w|unitsLabel
majorTickMarks,minorTickMarks|type:w
`;
