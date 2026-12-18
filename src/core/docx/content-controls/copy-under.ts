// Copies of blocks holding content controls, shared by the template fill (`repeat.ts`) and the
// items of a repeating section (`section-items.ts`): new block ids and a new id per control.
import { mapStoryBlocks } from '../cell-blocks';
import type { ContentControl } from '../content-control-model';
import type { Block } from '../model';
import { mapControls } from './controls';
import { freshId, type FillEnvironment } from './environment';

/** What a copy needs of a fill: the control ids in use. */
export type CopyEnvironment = Pick<FillEnvironment, 'used' | 'keptFormatting'>;

/** Every control of `blocks` but the ones `keep` names under a new id, the same for one control. */
export function freshControls(
	blocks: readonly Block[],
	env: CopyEnvironment,
	keep: (control: ContentControl) => boolean,
): Block[] {
	const ids = new Map<string, string>();
	return mapControls(blocks, (control) => {
		if (keep(control)) return control;
		let id = ids.get(control.id);
		if (!id) ids.set(control.id, (id = freshId(env)));
		// A copy is formatted like the control it copies.
		const kept = env.keptFormatting?.get(control.id);
		if (kept) env.keptFormatting!.set(id, kept);
		return { ...control, id };
	});
}

/** A copy of `blocks` with every block id rekeyed and new control ids. */
export const copyUnder = (
	blocks: readonly Block[],
	env: CopyEnvironment,
	keep: (control: ContentControl) => boolean,
	rekey: (id: string) => string,
): Block[] =>
	freshControls(
		mapStoryBlocks([...blocks], (paragraph) => ({ ...paragraph, id: rekey(paragraph.id) }), rekey),
		env,
		keep,
	);
