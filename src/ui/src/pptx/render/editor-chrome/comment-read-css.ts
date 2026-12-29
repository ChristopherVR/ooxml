import {
	NEW_COMMENT_CHIP_CLASS,
	UNREAD_COMMENT_ATTRIBUTE,
	UNREAD_LABEL_CLASS,
	UNREAD_SLIDE_ATTRIBUTE,
} from '../comment-read-cues';

/** The cues for unread comments (`comment-read-cues.ts`). System colours keep them in high contrast. */
export const EDITOR_COMMENT_READ_CSS = `
  .${NEW_COMMENT_CHIP_CLASS} {
    display: inline-block;
    padding: 0 6px;
    border: 1px solid transparent;
    border-radius: 8px;
    background: #0f6cbd;
    color: #fff;
    font-size: 11px;
    font-weight: 600;
    line-height: 16px;
  }
  .${UNREAD_LABEL_CLASS} {
    position: absolute;
    width: 1px;
    height: 1px;
    overflow: hidden;
    clip-path: inset(50%);
    white-space: nowrap;
  }
  button[${UNREAD_COMMENT_ATTRIBUTE}]::after,
  [${UNREAD_SLIDE_ATTRIBUTE}]::after {
    content: '';
    position: absolute;
    top: -4px;
    right: -4px;
    z-index: 1;
    box-sizing: border-box;
    width: 10px;
    height: 10px;
    border: 2px solid #fff;
    border-radius: 50%;
    background: #0f6cbd;
    pointer-events: none;
  }
  /* Under the slide's number: the preview's corners have the comment count and other marks. */
  [${UNREAD_SLIDE_ATTRIBUTE}]::after {
    top: auto;
    right: auto;
    bottom: 4px;
    inset-inline-start: 6px;
  }
  /* Changes by others: a dot in the thumbnail's margin, level with the preview. */
  [${UNREAD_SLIDE_ATTRIBUTE}='changes']::after {
    top: calc(50% - 5px);
    bottom: auto;
    inset-inline-start: 1px;
  }
  @media (forced-colors: active) {
    button[${UNREAD_COMMENT_ATTRIBUTE}]::after,
    [${UNREAD_SLIDE_ATTRIBUTE}]::after {
      border-color: Canvas;
      background: Highlight;
      forced-color-adjust: none;
    }
  }
`;
