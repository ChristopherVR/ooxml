import { BODY_SLOT_ATTRIBUTE, TASK_PANE_ATTRIBUTE } from './chrome-state';

const BODY = '[data-pptx-editor-chrome] [data-pptx-chrome="body"]';
const COMMENTS = '[data-pptx-comments-panel]';
const SELECTION = '[data-pptx-selection-pane]';
const ADD_IN = 'office-ui-add-in-pane';
const DESIGNER = 'pptx-ui-designer-pane';
const INSPECTOR = ':is([data-pptx-inspector], [data-pptx-chrome="inspector"])';
/** Slots and pane state are written by `observeEditorChromeState` (see `chrome-state.ts`). */
const SLOT = (token: string): string => `[${BODY_SLOT_ATTRIBUTE}~="${token}"]`;
const PANES = (token: string): string => `[${TASK_PANE_ATTRIBUTE}~="${token}"]`;
const PANE = SLOT('pane');

/** Keep the task pane in the right rail without taking a second column from the canvas. */
export const EDITOR_TASK_PANE_CSS = `
${COMMENTS} { position: relative; }
${COMMENTS} > button[data-pptx-comment-close] {
  position: absolute; inset-block-start: 4px; inset-inline-end: 4px;
  z-index: 1; display: grid; place-items: center; box-sizing: border-box;
  inline-size: 30px; block-size: 30px; padding: 0; border: 0; border-radius: 4px;
  color: inherit; background: transparent; cursor: pointer;
}
/* The number of comments ends its row, where the Close button is. */
${COMMENTS} > button[data-pptx-comment-close] ~ * [data-pptx-comments-count] {
  margin-inline-end: 36px;
}
${COMMENTS} > button[data-pptx-comment-close]:hover { background: var(--pptx-accent); }
${COMMENTS} > button[data-pptx-comment-close] svg {
  display: block; inline-size: 16px; block-size: 16px;
  fill: none; stroke: currentColor; stroke-width: 1.6; stroke-linecap: round;
}
${COMMENTS} button[data-pptx-comment-post] {
  align-self: flex-end; display: block; inline-size: fit-content; min-block-size: 28px;
  margin-inline-start: auto; padding: 4px 12px; border: 0; border-radius: 4px;
  background: var(--pptx-primary, var(--office-accent));
  color: var(--pptx-primary-foreground, var(--office-accent-foreground, white));
  font: inherit; font-weight: 600; cursor: pointer;
}
@media (forced-colors: active) {
  ${COMMENTS} button[data-pptx-comment-post] {
    forced-color-adjust: none; background: Highlight; color: HighlightText;
  }
}
${COMMENTS} button[data-pptx-comment-post]:disabled { opacity: .45; cursor: default; }
${COMMENTS} button[data-pptx-comment-post]:hover:enabled { filter: brightness(.92); }
@media (max-width: 767px), (pointer: coarse) {
  ${COMMENTS} > button[data-pptx-comment-close] { inline-size: 44px; block-size: 44px; }
  ${COMMENTS} > button[data-pptx-comment-close] ~ * [data-pptx-comments-count] {
    margin-inline-end: 50px;
  }
  ${COMMENTS} button[data-pptx-comment-post] { min-block-size: 44px; }
}
@media (min-width: 768px) {
  ${BODY} > ${PANE}:not(${ADD_IN}) {
    position: relative;
    order: 1;
    flex: 0 0 clamp(224px, 30%, var(--office-side-pane-width, 320px));
    min-inline-size: 0 !important;
    min-block-size: 0;
  }
  ${BODY} > ${PANE} :is(${INSPECTOR}, ${SELECTION}) { inline-size: 100% !important; min-inline-size: 0; }
  ${BODY}${PANES('add-in')}:not(${PANES('designer')}) > ${PANE}:not(${ADD_IN}),
  ${BODY}${PANES('designer')} > ${PANE}:not(${DESIGNER}),
  ${BODY}${PANES('selection')} > ${SLOT('comments')}:not(${SLOT('selection')}) {
    display: none;
  }
  ${BODY}${PANES('open')} > ${SLOT('inspector')}:not(${PANE}),
  ${BODY}${PANES('open')} > [role="separator"]${SLOT('inspector-separator')} {
    display: none;
  }
}
`;
