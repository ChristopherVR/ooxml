import {
	BODY_SLOT_ATTRIBUTE,
	LAST_REGION_ATTRIBUTE,
	VIEWPORT_HOST_ATTRIBUTE,
} from './chrome-state';
import { FIELD_PART_ATTRIBUTE, FIELD_ROW_ATTRIBUTE, FIELD_ROWS_ATTRIBUTE } from './field-rows';

/**
 * The cards look (`data-office-look="cards"` on the editor or an ancestor, see `ooxml-ui/theme`):
 * the ribbon, thumbnail rail, canvas, notes and side pane float as cards on a workspace
 * background. Shape, elevation and density only; every colour comes from the viewer's palette.
 * Appended last to the chrome sheet so these rules win over the default look at equal weight.
 */
export const EDITOR_CARDS_ROOT =
	':is([data-office-look="cards"] [data-pptx-editor-chrome], [data-pptx-editor-chrome][data-office-look="cards"])';

const C = EDITOR_CARDS_ROOT;
const LIGHT_SHADOW = '0 1px 3px rgb(60 64 67 / 20%), 0 2px 6px rgb(60 64 67 / 8%)';
const FIELD =
	':is(input:not([type="checkbox"]):not([type="radio"]):not([type="color"]):not([type="range"]):not([type="file"]), select, pptx-ui-select)';
/** Cards inside the side pane: the marked ones, Vanilla's sections and bordered utility-class boxes. */
const INNER_CARD =
	':is([data-pptx-chrome="inspector-card"], .pptx-editor-card, .pptxv-inspector-section, fieldset, div.border.bg-card.p-2)';
const LAST = `[${LAST_REGION_ATTRIBUTE}]`;
const PANE = `${C} [data-pptx-chrome="inspector"]`;
const ROW = `${PANE} [${FIELD_ROW_ATTRIBUTE}]`;
const row = (kind: string): string => `${PANE} [${FIELD_ROW_ATTRIBUTE}="${kind}"]`;
const part = (name: string): string => `[${FIELD_PART_ATTRIBUTE}="${name}"]`;
/** What holds rows inside a section of the Format pane, whose own padding stays. */
const SECTION_ROWS = `${PANE} :is(pptx-ui-format-section, office-ui-format-section) [${FIELD_ROWS_ATTRIBUTE}]`;
const SURFACES =
	'[data-pptx-chrome="slides"], [data-pptx-chrome="inspector"], [data-pptx-chrome="notes"]';
const SURFACE = `:is(${SURFACES})`;
/** The slot of an open Comments, Selection, Designer or add-in pane, and the panels one can hold. */
const TASK_PANE = `[${BODY_SLOT_ATTRIBUTE}~="pane"]`;
const PANELS =
	'[data-pptx-comments-panel], [data-pptx-selection-pane], [data-pptx-chrome="inspector"]';

export const EDITOR_CARDS_CSS = `
@media (min-width: 768px) {
  ${C} {
    --_pptx-card: var(--pptx-background);
    --_pptx-card-edge: var(--office-card-border, transparent);
    --_pptx-card-shadow: var(--office-shadow-card, ${LIGHT_SHADOW});
    --_pptx-gap: var(--office-workspace-gap, 12px);
    /* Light: a step darker than the cards; dark: a step lighter than the background. */
    background: var(--office-workspace, color-mix(in oklab, var(--pptx-secondary) 55%, var(--pptx-background)));
  }
  ${C} [data-pptx-title-bar] { background: transparent; border-bottom-color: transparent; }
  ${C} [data-pptx-chrome="ribbon"] {
    margin: 0 var(--_pptx-gap); box-sizing: border-box;
    border: 1px solid var(--_pptx-card-edge); border-radius: var(--office-radius-toolbar, 12px);
    background: var(--_pptx-card); box-shadow: var(--_pptx-card-shadow);
  }
  ${C} [data-pptx-chrome="ribbon"] :is([data-pptx-chrome="ribbon-primary"], [data-pptx-chrome="ribbon-tabs"], [data-pptx-chrome="ribbon-content"]) {
    background: transparent;
  }
  ${C} [data-pptx-chrome="ribbon-primary"] { border-radius: var(--office-radius-toolbar, 12px) var(--office-radius-toolbar, 12px) 0 0; }
  ${C} [data-pptx-chrome="body"] {
    gap: var(--_pptx-gap); padding: var(--_pptx-gap) var(--_pptx-gap) 0; box-sizing: border-box;
  }
  /* A splitter covers the gap it sits in instead of adding to it. */
  ${C} [data-pptx-chrome="body"] > [role="separator"] { margin-inline: calc(-1 * var(--_pptx-gap)); }
  ${C} ${SURFACE} {
    box-sizing: border-box; border: 1px solid var(--_pptx-card-edge);
    border-radius: var(--office-radius-surface, 14px);
    background: var(--_pptx-card); box-shadow: var(--_pptx-card-shadow);
  }
  /* The slot of a task pane is the card; the panel inside it is flat. */
  ${C} [data-pptx-chrome="body"] > ${TASK_PANE} {
    box-sizing: border-box; overflow: hidden; border: 1px solid var(--_pptx-card-edge);
    border-radius: var(--office-radius-surface, 14px);
    background: var(--_pptx-card); box-shadow: var(--_pptx-card-shadow);
  }
  ${C} [data-pptx-chrome="body"] > ${TASK_PANE} :is(${PANELS}) {
    border: 0; border-radius: 0; background: transparent; box-shadow: none;
  }
  ${C} [data-pptx-chrome="slides"] { overflow: hidden; }
  ${C} [data-pptx-chrome="slides"] [data-pptx-chrome="slide-list"] { padding-top: 8px; }
  ${C} [data-pptx-chrome="slide-row"] { border-radius: var(--office-radius-control, 7px); }
  /* The rail is as light as a slide, so an unselected slide needs an edge of its own. */
  ${C} [data-pptx-chrome="slide-frame"] { border-radius: 4px; box-shadow: 0 0 0 1px var(--pptx-border); }
  ${C} [data-pptx-chrome="slide-footer"] { border-top-color: transparent; }
  ${C} [data-pptx-chrome="body"] [${VIEWPORT_HOST_ATTRIBUTE}] { background: transparent; }
  ${C} [data-pptx-chrome="body"] [data-pptx-viewport] {
    box-sizing: border-box; border: 1px solid var(--_pptx-card-edge);
    border-radius: var(--office-radius-surface, 14px);
    background: var(--_pptx-card); box-shadow: var(--_pptx-card-shadow);
  }
  ${C} [data-pptx-chrome="notes"] { width: auto; margin: var(--_pptx-gap) var(--_pptx-gap) 0; overflow: hidden; }
  ${C} [data-pptx-chrome="notes-header"] { padding-inline: 14px; }
  /* Without a status bar (a host can hide it) the last card keeps its distance from the edge. */
  ${C} [data-pptx-chrome="notes"]${LAST} { margin-bottom: var(--_pptx-gap); }
  ${C} [data-pptx-chrome="body"]${LAST} { padding-bottom: var(--_pptx-gap); }
  ${C} pptx-ui-status-bar { margin-top: 4px; background: transparent; border-top-color: transparent; }
  ${C} pptx-ui-status-bar::part(bar) { padding-inline: calc(var(--_pptx-gap) + 2px); }

  /* The side pane: 320px, a segmented tab strip and a roomier Format pane. */
  ${C} [data-pptx-chrome="body"] > [${BODY_SLOT_ATTRIBUTE}~="inspector-host"],
  ${C} [data-pptx-chrome="inspector"] { min-width: var(--office-side-pane-width, 320px); }
  ${C} [data-pptx-chrome="inspector-header"] {
    padding: 10px 12px; border-bottom-color: color-mix(in oklab, var(--pptx-border) 60%, transparent);
  }
  ${C} [data-pptx-chrome="inspector-tabs"] {
    padding: 3px; border-radius: var(--office-radius-control, 7px); background: var(--pptx-accent);
  }
  ${C} [data-pptx-chrome="inspector-tabs"] button { border-radius: 5px; min-height: 28px; }
  ${C} [data-pptx-chrome="inspector-tabs"] button[aria-selected="true"] {
    /* Important: one binding marks its selected tab with an important accent fill. */
    background: var(--_pptx-card) !important; color: var(--pptx-foreground) !important;
    box-shadow: var(--_pptx-card-shadow), inset 0 0 0 1px var(--_pptx-card-edge);
  }
  ${C} [data-pptx-chrome="inspector"] { font-variant-numeric: tabular-nums; }
  ${C} [data-pptx-chrome="inspector-body"] { padding: 4px 14px 14px; }
  ${C} [data-pptx-chrome="inspector"] :is(pptx-ui-format-section, office-ui-format-section) {
    border-bottom-color: color-mix(in oklab, var(--pptx-border) 70%, transparent);
  }
  ${C} :is([data-pptx-chrome="inspector-heading"], .pptx-editor-heading) {
    font-size: 11px; line-height: 16px; font-weight: 600; letter-spacing: 0.06em; text-transform: uppercase;
  }
  ${C} [data-pptx-chrome="inspector"] ${INNER_CARD} {
    padding: 6px 0 10px; border: 0; border-radius: 0; background: transparent;
  }
  ${C} [data-pptx-chrome="inspector"] ${FIELD} {
    box-sizing: border-box; height: var(--office-pane-field-height, 32px);
    min-height: var(--office-pane-field-height, 32px);
    border-radius: var(--office-radius-control, 7px);
  }
  /*
   * Every field row is one line of the same two columns: the caption, then its control; a unit, a
   * second field or a button follows in a column as wide as itself. Important: the bindings size
   * these with scoped styles and utility classes of any weight.
   */
  ${ROW} {
    box-sizing: border-box; width: 100% !important; max-width: none; min-width: 0; flex: none;
    margin-inline: 0; padding: 0; border: 0; text-align: start; font-size: 12px; line-height: 16px;
  }
  ${row('field')} {
    display: grid !important; grid-template-columns: 40% minmax(0, 1fr) auto auto auto !important;
    grid-auto-flow: row dense; grid-column: 1 / -1 !important; align-items: center; gap: 6px 0 !important;
    min-height: var(--office-pane-field-height, 32px);
  }
  ${row('field')} > * { box-sizing: border-box; min-width: 0; max-width: none; margin: 0; }
  ${row('field')} > ${part('caption')} {
    grid-column: 1; width: auto; padding: 0; font: inherit; font-weight: 400;
    text-align: start; white-space: normal; overflow-wrap: anywhere;
  }
  ${row('field')} > ${part('control')} {
    grid-column: 2; width: calc(100% - 8px) !important; margin-inline-start: 8px; text-align: start;
  }
  ${row('field')} > ${part('more')} { margin-inline-start: 8px; text-align: start; white-space: nowrap; }
  ${row('field')} input:is([type="text"], [type="number"]) { padding-inline: 8px; }
  ${row('field')} > ${part('control')} > input { box-sizing: border-box; flex: 1 1 0; width: 100%; min-width: 0; }
  ${row('field')} > ${part('line')} { grid-column: 1 / -1; }
  ${row('field')} input[type="color"] {
    box-sizing: border-box; width: 100%; min-width: 0; height: var(--office-pane-field-height, 32px);
    padding: 4px; border-radius: var(--office-radius-control, 7px);
  }
  ${row('field')} > ${part('more')}:is(input[type="color"]) { width: 48px; }
  ${row('field')} > ${part('more')}:is(input[type="text"], input[type="number"]) { width: 64px; }
  ${row('check')} {
    display: flex !important; align-items: center; justify-content: flex-start; gap: 8px; min-height: 24px;
  }
  /* A check box comes before its text, whichever way round a binding writes them. */
  ${row('check')} > :is(pptx-ui-checkbox, input) { order: -1; flex: none; margin: 0; }
  ${row('check')} > * { font: inherit; font-weight: 400; }
  ${row('block')} {
    display: flex; flex-direction: column; align-items: stretch; gap: 4px; grid-column: 1 / -1;
  }
  ${row('block')} > * { box-sizing: border-box; max-width: 100%; text-align: start; }
  /* The palette right under a colour's row repeats its caption, for assistive technology only. */
  ${row('palette')} { display: block; position: relative; }
  ${row('palette')} > :first-child { position: absolute; clip-path: inset(50%); }
  /* What holds the rows adds no indent of its own, so rows of nested groups line up too. */
  ${PANE} [${FIELD_ROWS_ATTRIBUTE}] {
    flex-flow: column nowrap !important; align-items: stretch !important; grid-column: 1 / -1; gap: 6px 10px;
  }
  ${PANE} :is(.pptxv-inspector-section, .pptxv-inspector-section div)[${FIELD_ROWS_ATTRIBUTE}]:not([hidden]) { display: flex; }
  ${PANE} .pptxv-inspector-section [${FIELD_ROW_ATTRIBUTE}] { margin-block: 0; }
  ${SECTION_ROWS} {
    box-sizing: border-box; width: 100%; max-width: 100%; min-width: 0; margin-inline: 0; padding-inline: 0; border-inline: 0;
  }
  ${SECTION_ROWS}:first-child { margin-top: 0; padding-top: 0; }
  ${PANE} .pptx-ng-inspector { padding: 0; background: transparent; }
  ${C} [data-pptx-chrome="inspector"] :is(.grid, [data-pptx-chrome="presentation-fields"]) { gap: 8px 10px; }
  ${C} :is(pptx-ui-theme-editor, pptx-ui-chart-format-pane):not([inline]) {
    overflow: hidden; border-left-color: transparent;
    border-radius: var(--office-radius-surface, 14px);
    box-shadow: var(--office-shadow-card-strong, ${LIGHT_SHADOW});
  }
  ${C} [data-pptx-chrome="theme-editor"] {
    border-left: 0; border-radius: var(--office-radius-surface, 14px);
    box-shadow: var(--office-shadow-card-strong, ${LIGHT_SHADOW});
  }
}
@media (min-width: 768px) and (forced-colors: active) {
  ${C} :is(${SURFACES}, ${TASK_PANE}, [data-pptx-chrome="ribbon"], [data-pptx-viewport]) { border-color: CanvasText; }
  ${C} [data-pptx-chrome="inspector-tabs"] button[aria-selected="true"] {
    forced-color-adjust: none; background: Highlight !important; color: HighlightText !important;
    box-shadow: none;
  }
}
`;
