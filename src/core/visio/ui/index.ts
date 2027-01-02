export * from './contract';
export * from './theme';
export * from './customization';
export * from './collab-presence';
export * from './collab-options';
export * from './demo-document';
export * from './diagnostics';
export * from './document-history';
export * from './document-text-search';
export * from './edit-commands';
export * from './edit-error';
export * from './foreign-vector-budget';
export * from './scene-details';
export * from './scene-validation';
export * from './snapshot-scene';
export { visioOutputDocument, type VisioOutput } from './output-scene';
export * from './page-edit';
export * from './line-edit';
export * from './connection-points';
export * from './connector-preview';
export * from './shape-id';
export * from './shape-duplicate';
export * from './shape-group';
export * from './fill-pattern-transform';
export * from './path-box';
export * from './shape-box';
export * from './effect-boxes';
export * from './effect-budget';
export { visioShadowCast } from '../shadow';
export { closedOutline, visioFillOutline } from '../fill-outline';
export { visioGradientInstances } from './gradient-details';
export { visioPatternShapes } from '../pattern-shapes';
export { visioScaleParts, type VisioScalePart } from '../scale-parts';
export * from './line-parts';
export * from './letter-lines';
export * from './vertical-text';
export * from './run-position';
export { hasLetterLine } from '../run-measures';
export {
	childScene,
	inchesPerUnit,
	isTurned,
	planeMatrix,
	solidRender,
	turnMatrix,
	type Scene,
	type SolidRender,
} from '../scene-3d';
export {
	drawingOrder,
	drawSceneMembers,
	hasVisioSolids,
	loadVisioSolids,
	visioConvergence,
	visioSolidBudget,
	visioSolids,
	visioSolidParts,
	type SolidBudget,
	type SolidParts,
	type SolidPath,
} from './solids';
export { visioShapeSvgBytes } from './svg-estimate';
export {
	visioRenderedGradientStops,
	visioStrokeGradient,
	visioRenderedGradientStopCount,
	VisioGradientStopCounter,
	visioSampledStopsKey,
} from '../native-gradient-stops';
export { visioArrowReach } from '../filled-arrow';

export * from './rotation-preview';

export * from './shape-rotation';
export * from './shape-order';
export * from './shape-change';
export * from './formatting';
export * from './own-paint';
export * from './shape-arrange';

export * from './selection';
export { visioHidesMembers, visioShows } from '../visibility';
export { FORMATTING_COMPUTED } from '../edit-formatting-commands';
export {
	PROTECTED_BACKGROUNDS,
	PROTECTED_MASTERS,
	visioProtectionRefusal,
	visioSelectionLocked,
} from '../document-protection';
export * from './shape-clipboard';
export * from './shape-move';
export * from './size-position';
export * from './marquee';
export * from './auto-connect';
export * from './shape-resize';
export * from './selection-resize';
export * from './resize-snap';
export * from './geometry-expectation';
export * from './draw-plan';
export * from './draw-path-plan';
export * from './dashed-path';
export * from './cut-path';
export * from './line-dash';
export * from './shape-formatting';
export * from './shape-effects';
export * from './text-replace';
export * from './change-case';
export * from './format-painter';
export * from './svg-stroke';
export * from './pen-scale';
export * from './thin-line';
export { extendedOutline, joinedOutline, visioDashedOutline } from './dash-start';
export * from './compound-line';
export * from './page-size';
export * from './page-setup';
export { visioPictureTone, type VisioPictureTone } from './picture-tone';
export * from './picture-filter';
export * from './ruler-grid';
export * from './insert';
export * from './icon-insert';
export * from './diagram-check';
export * from './diagram-check-stored';
export * from './shape-report';
export * from './subprocess';
export * from './diagram-parts';
export * from './swimlane';
export * from './org-chart';
export * from './org-chart-edit';
export * from './org-chart-import';
export * from './org-chart-layout';
export * from './data-table';
export * from './data-graphics';
export * from './data-graphic-items';
export * from './data-visualizer';
export * from './data-visualizer-edits';
export * from './auto-layout';
export * from './select-by-type';
export * from './layer-assign';
export * from './guides';
export * from './paste-text';
export * from './text-draft';
export * from './text-range-format';
export * from './text-format-changes';
export { loadVisioTextClipboard } from './text-clipboard-load';
export * from './text-dialog';
export * from './text-block';
export { visioLineMargin } from '../paragraph-insets';
export * from './text-field-catalog';
export * from './sample-drawing';
export * from './master-drop';
export * from './templates';
export { mergeVisioRuleResults, type VisioCheckedRule } from '../validation-issues';
export { PICTURE_LINE_WIDTH, widenPictureLines } from './picture-lines';
