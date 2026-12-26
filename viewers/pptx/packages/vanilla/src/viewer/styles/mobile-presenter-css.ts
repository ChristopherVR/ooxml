/**
 * The phone presenter console (`viewer/presenter/mobile-presenter-view.ts`).
 *
 * One column in portrait; in landscape the shared `mobilePresenterLayout`
 * makes the root a grid through inline styles, which override `display` here.
 * Colours come from the themed `--pptx-*` tokens, as the split-screen
 * console's do. The navigator's metrics are the `--pptx-pv-*` properties the
 * console root carries.
 */
export const MOBILE_PRESENTER_CSS = `
.pptxv-mpresenter {
	position: absolute;
	inset: 0;
	z-index: var(--pptx-pv-z);
	display: flex;
	flex-direction: column;
	padding: env(safe-area-inset-top, 0px) env(safe-area-inset-right, 0px)
		env(safe-area-inset-bottom, 0px) env(safe-area-inset-left, 0px);
	background: var(--pptx-card);
	color: var(--pptx-foreground);
	font-family: inherit;
}
.pptxv-mpresenter-header,
.pptxv-mpresenter-next,
.pptxv-mpresenter-ctl {
	display: flex;
	flex-shrink: 0;
	align-items: center;
	gap: 12px;
	padding: 8px 16px;
}
.pptxv-mpresenter-header {
	justify-content: space-between;
	border-bottom: 1px solid var(--pptx-border);
}
.pptxv-mpresenter-timer { display: flex; flex-direction: column; }
.pptxv-mpresenter-elapsed,
.pptxv-mpresenter-counter {
	font-family: ui-monospace, monospace;
	font-variant-numeric: tabular-nums;
}
.pptxv-mpresenter-elapsed { color: var(--pptx-primary); font-size: 18px; }
.pptxv-mpresenter-counter { font-size: 14px; }
.pptxv-mpresenter button {
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: 6px;
	min-width: 44px;
	min-height: 44px;
	border: 0;
	border-radius: 4px;
	background: var(--pptx-secondary);
	color: inherit;
	font: inherit;
	cursor: pointer;
}
.pptxv-mpresenter button:disabled { opacity: .4; cursor: not-allowed; }
.pptxv-mpresenter .pptxv-mpresenter-exit { background: transparent; }
.pptxv-mpresenter-tools { flex: none; }
.pptxv-mpresenter-main {
	display: flex;
	flex-shrink: 0;
	align-items: center;
	justify-content: center;
	background: #000;
}
/* touch-action: a stroke must not scroll the page or pull it to refresh. */
.pptxv-mpresenter-stage {
	position: relative;
	flex-shrink: 0;
	overflow: hidden;
	touch-action: none;
}
.pptxv-mpresenter-next { border-bottom: 1px solid var(--pptx-border); }
.pptxv-mpresenter-thumb {
	position: relative;
	flex-shrink: 0;
	overflow: hidden;
	border: 1px solid var(--pptx-border);
	border-radius: 4px;
}
.pptxv-mpresenter-notes {
	display: flex;
	flex: 1;
	flex-direction: column;
	gap: 4px;
	min-height: 0;
	padding: 8px 16px;
}
.pptxv-mpresenter-notes-body {
	flex: 1;
	overflow-y: auto;
	padding: 8px 12px;
	border: 1px solid var(--pptx-border);
	border-radius: 4px;
	font-size: 15px;
	line-height: 1.6;
	white-space: pre-wrap;
}
.pptxv-mpresenter-ctl {
	justify-content: space-between;
	border-top: 1px solid var(--pptx-border);
	-webkit-user-select: none;
	user-select: none;
}
.pptxv-mpresenter-ctl button { flex: 1; }
/* An icon without a size takes all the room it gets. */
.pptxv-mpresenter-ctl svg { flex: none; width: 18px; height: 18px; }
`;
