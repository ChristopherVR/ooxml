import {
	COMPACT_ARRANGE_GROUPS,
	MANIFEST_TAB_ATTRIBUTE,
	STACK_SMALL_ATTRIBUTE,
} from './chrome-state';

/**
 * A contextual Arrange group. The repeated hooks outrank the Home strips' own row rules
 * (`[data-ribbon-control^="home."]`, the Home Arrange row's order and the strip sheet's `.wrap`).
 */
const ARRANGE = `[data-pptx-editor-chrome] [data-pptx-chrome="ribbon-content"][data-pptx-chrome] :is(${COMPACT_ARRANGE_GROUPS})[${STACK_SMALL_ATTRIBUTE}]`;
/**
 * Every wrapper a binding or a shared strip puts between the group and its buttons. Flattened, the
 * buttons are the items of the group's three-row grid (`data-stack-small`, set by chrome-state),
 * whichever way the binding nests them.
 */
const ARRANGE_WRAPPERS = [
	'div[data-pptx-arrange-host]',
	'[data-pptx-chrome="arrange-controls"]',
	'[data-pptx-chrome="arrange-extras"]',
	'[data-pptx-chrome="control-fragment"]',
	'[data-pptx-chrome="duplicate-controls"]',
	...['align', 'flip', 'shape', 'order', 'edit'].map(
		(family) => `pptx-ui-ribbon-home-arrange-${family}`,
	),
	'pptx-ui-picture-ribbon',
	'pptx-ui-contextual-ribbon',
	'.contextual-fields',
	'.home',
	'.wrap',
	'.cluster',
	'.free',
].join(', ');
/**
 * The column-by-column order of the compact group, three small buttons a column. PowerPoint's
 * first column is Bring Forward, Send Backward and Selection Pane; the align, distribute, rotate
 * and flip commands its Align and Rotate menus hold follow, then the viewer's wider Merge Shapes,
 * outline width and Crop.
 */
const ARRANGE_ORDER = [
	'[data-ribbon-control="home.arrange.bringForward"]',
	'[data-ribbon-control="home.arrange.sendBackward"]',
	'[data-ribbon-control$=".arrange.selectionPane"]',
	'[data-ribbon-control="home.arrange.bringToFront"]',
	'[data-ribbon-control="home.arrange.sendToBack"]',
	'[data-ribbon-control="home.arrange.group"]',
	...['left', 'centerH', 'right', 'top', 'middle', 'bottom'].map((edge) => `[data-part="${edge}"]`),
	'[data-part="distribute-horizontal"]',
	'[data-part="distribute-vertical"]',
	'[data-ribbon-control="home.arrange.ungroup"]',
	'[data-ribbon-control$=".arrange.rotateRight"]',
	'[data-ribbon-control$=".arrange.rotateLeft"]',
	'[data-ribbon-control="home.arrange.mergeShapes"]',
	'[data-ribbon-control="home.arrange.flipHorizontal"]',
	'[data-ribbon-control="home.arrange.flipVertical"]',
	'[data-ribbon-control="home.arrange.outlineWidth"]',
	'[data-ribbon-control="home.arrange.crop"]',
]
	.map((selector, index) => `  ${ARRANGE} ${selector} { order: ${index + 1}; }`)
	.join('\n');

export const EDITOR_RIBBON_CSS = `
[data-pptx-chrome="ribbon"][${MANIFEST_TAB_ATTRIBUTE}]
  :is([data-pptx-chrome="ribbon-content"], [data-pptx-chrome="ribbon-primary"]) {
  display: none !important;
}
[data-pptx-editor-chrome] .contextual-fields > pptx-ui-ribbon-gallery[mode="inline"] {
  grid-row: span 3;
}
[data-pptx-editor-chrome] .contextual-number {
  display: flex; align-items: center; justify-content: space-between;
  gap: 6px; font-size: 12px; white-space: nowrap;
}
[data-pptx-editor-chrome] .contextual-number > input {
  box-sizing: border-box; width: 68px; height: 24px; padding: 0 4px;
  border: 1px solid var(--pptx-border); border-radius: var(--pptx-radius, 4px);
  background: var(--pptx-background); color: var(--pptx-foreground);
}
[data-pptx-editor-chrome] .contextual-number > input:disabled { opacity: 0.5; }
[data-pptx-editor-chrome] .contextual-color {
  display: inline-flex; align-items: center; gap: 6px; min-height: 24px;
  padding: 0 6px; font-size: 12px; white-space: nowrap;
}
[data-pptx-editor-chrome] .contextual-color > input {
  box-sizing: border-box; width: 18px; height: 18px; padding: 0; border: 0; background: transparent;
}
@media (min-width: 901px) and (pointer: fine) {
  /* A compact Arrange group: the controls stack three to a column instead of one long row. */
  ${ARRANGE} :is(${ARRANGE_WRAPPERS}) { display: contents; }
  ${ARRANGE} .pptx-rb-sep { display: none; }
  /* Rotate and Selection Pane: small icon buttons the size of the strips' buttons. */
  ${ARRANGE} pptx-ui-ribbon-command[icon-only] {
    --office-target-size: 24px; --office-space-2: 4px; --office-icon-size-ml: 16px;
  }
${ARRANGE_ORDER}
  /* Picture Format crops from its own Size group, as PowerPoint does; Arrange does not repeat it. */
  ${ARRANGE}[data-ribbon-group="pictureFormat.arrange"] [data-ribbon-control="home.arrange.crop"] {
    display: none;
  }
}
@media (min-width: 768px) {
  [data-pptx-editor-chrome] [data-pptx-chrome="ribbon"] {
    background: color-mix(in oklab, var(--pptx-secondary) 50%, transparent);
    color: var(--pptx-foreground); border-bottom: 1px solid var(--pptx-border);
  }
  /* Full-screen mode lays the whole ribbon over the slide: the half-transparent fill above
     would let the slide show through, so the page background goes underneath it. */
  [data-pptx-editor-chrome] [data-pptx-chrome="ribbon"][data-ribbon-display="fullScreen"][data-ribbon-peek] {
    background:
      linear-gradient(
        color-mix(in oklab, var(--pptx-secondary) 50%, transparent),
        color-mix(in oklab, var(--pptx-secondary) 50%, transparent)
      ),
      var(--pptx-background);
  }
  [data-pptx-editor-chrome] [data-pptx-chrome="ribbon-primary"] {
    min-height: 32px; height: 32px; padding: 2px 6px; gap: 2px;
    border: 0; box-sizing: border-box;
  }
  /* The tab row is the shared \`pptx-ui-ribbon-tabs\`: its tabs and underline are drawn in its
     shadow root from --office-* tokens, so only the row's box is set here. */
  [data-pptx-editor-chrome] [data-pptx-chrome="ribbon-tabs"] {
    display: block; min-height: 35px; padding: 0 4px; box-sizing: border-box;
  }
  [data-pptx-editor-chrome] [data-pptx-chrome="ribbon-content"] {
    min-width: 0; max-width: 100%; min-height: 92px; padding: 2px 4px; gap: 0; box-sizing: border-box;
  }
  [data-pptx-editor-chrome] [data-pptx-chrome="ribbon-group-label"] {
    font-size: 9px; line-height: 9px; font-weight: 400;
    color: var(--pptx-muted-foreground); text-align: center;
  }
}
`;
