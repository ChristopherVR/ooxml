// Undo and redo after others changed the drawing. Loads when that happens.
import { type DrawingLink, replayChanges } from 'ooxml-core/visio/collab';
import type { HistoryMove, ReplayedMove } from 'ooxml-core/visio/ui';
import type { SelectionHistory } from './controller';
import { followPage, followSelection } from './received-view';

/** Makes the step's own changes in the drawing as it is now, and finds its selections there. */
export async function replayStep(
	{ kind, replay }: HistoryMove,
	selections: SelectionHistory | undefined,
): Promise<[ReplayedMove, SelectionHistory | undefined]> {
	const { from, to, current, link } = replay!;
	const { bytes, carried } = await replayChanges(from, to, current, link);
	const links = kind === 'undo' ? ([carried.mine, link] as const) : ([link, carried.mine] as const);
	return [{ bytes, link: carried.mine }, selections && selectionsIn(selections, ...links)];
}

/** The selections of a step whose snapshots were made anew, by the links to them. */
function selectionsIn(
	step: SelectionHistory,
	before: DrawingLink | undefined,
	after: DrawingLink | undefined,
): SelectionHistory {
	const { pageId, beforePageId = pageId, afterPageId = pageId } = step;
	return {
		...step,
		beforePageId: followPage(before, beforePageId) ?? '',
		afterPageId: followPage(after, afterPageId) ?? '',
		before: followSelection(before, beforePageId, step.before),
		after: followSelection(after, afterPageId, step.after),
	};
}
