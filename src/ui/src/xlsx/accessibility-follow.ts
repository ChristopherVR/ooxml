import { checkAccessibility, type Workbook } from 'ooxml-core/xlsx';
import { followAccessibility, type AccessibilityFollower } from '../chrome/accessibility-host';
import type { AccessibilityStatus } from '../chrome/accessibility-watch';
import type { EditorCore } from './editor-core';

/** As many cells as the Accessibility pane reads. */
const MAX_CELLS = 50_000;

/** Errors and warnings, as the pane lists them. */
const findingsToInvestigate = (workbook: Workbook): number =>
	checkAccessibility(workbook, { maxCells: MAX_CELLS }).issues.filter(
		({ severity }) => severity !== 'tip',
	).length;

/** File > Options > Accessibility at work in Excel. A surface without a shell shows no status. */
export function followWorkbookAccessibility(
	core: EditorCore,
	chrome: readonly HTMLElement[] = [],
	show?: (status: AccessibilityStatus | undefined) => void,
): AccessibilityFollower {
	const { ctx } = core;
	let edits = 0;
	let known: Workbook | undefined;
	const stopEdits = ctx.onModelChange(() => edits++);
	const follower = followAccessibility({
		element: core.host,
		chrome,
		problemEvent: 'workbook-error',
		...(show && {
			check: {
				revision() {
					const workbook = ctx.workbook();
					if (workbook !== known) edits++;
					known = workbook;
					return workbook && !core.isHidden('review.accessibility') ? edits : undefined;
				},
				check() {
					const workbook = ctx.workbook();
					return workbook ? findingsToInvestigate(workbook) : 0;
				},
				show,
			},
		}),
		changed: () => {
			ctx.grid()?.refreshPreferences?.();
			core.requestRender();
		},
	});
	return {
		touch: follower.touch,
		detach() {
			stopEdits();
			follower.detach();
		},
	};
}
