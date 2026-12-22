// Insert > Repeating Section Content Control: a section with one item around the selected
// paragraphs of a story or cell, or around the selected rows of a table, as Word 16 inserts it.
import {
	freshControlId,
	isContentControlLocked,
	type ContentControl,
} from '../content-control-model';
import { mapBlockLists } from '../mail-merge/stories';
import type { Block, DocumentModel, Table } from '../model';
import { withChain, asTable, fromTable } from './chains';
import { forEachControl } from './controls';
import { levelsAround, type Level } from './section-place';

/**
 * `locked`: what is around the selection may not be edited. `crossing`: it cuts a control or merge
 * in two. `nested`: it holds a table that is in a cell, which cannot be saved in a control there.
 */
export type WrapRefusal = 'locked' | 'crossing' | 'nested';

const ids = (chain: readonly ContentControl[] | undefined) =>
	new Set((chain ?? []).map((control) => control.id));

/** The innermost list holding both paragraphs; two cells of one table are in its rows. */
function commonLevel(
	blocks: readonly Block[],
	from: string,
	to: string,
): { level: Level; from: number; to: number; around: ContentControl[] } | undefined {
	const starts = levelsAround(blocks, from);
	const ends = levelsAround(blocks, to);
	const around: ContentControl[] = [];
	let found: ReturnType<typeof commonLevel>;
	for (const [depth, level] of starts.entries()) {
		const end = ends[depth];
		if (!end || end.kind !== level.kind) break;
		const [a, b] = [Math.min(level.index, end.index), Math.max(level.index, end.index)];
		found = { level, from: a, to: b + 1, around: [...around] };
		around.push(...level.chains[level.index]!);
		if (a !== b) break;
		if (level.kind === 'rows') {
			const cellOf = (id: string, unit: Table) =>
				unit.rows[0]!.findIndex(
					(cell) => levelsAround(cell.sourceBlocks ?? cell.paragraphs, id).length,
				);
			const unit = level.units[a] as Table;
			const column = cellOf(from, unit);
			// Cells of one row: the row repeats.
			if (column !== cellOf(to, unit)) break;
			const control = unit.rows[0]![column]?.contentControl;
			if (control) around.push(control);
		}
	}
	return found;
}

/** The story with a new section around the paragraphs or rows from paragraph `from` to `to`. */
export function insertRepeatingSection(
	model: DocumentModel,
	blocks: readonly Block[],
	from: string,
	to: string,
): Block[] | WrapRefusal | undefined {
	const place = commonLevel(blocks, from, to);
	if (!place) return undefined;
	const { level } = place;
	const chains = level.chains.slice(place.from, place.to);
	if (
		level.besideTable &&
		level.units.slice(place.from, place.to).some((unit) => unit.type === 'table')
	)
		return 'nested';
	let shared = 0;
	while (chains.every((chain) => chain[shared] && chain[shared]!.id === chains[0]![shared]!.id))
		shared++;
	const common = chains[0]!.slice(0, shared);
	const rowUnit = level.kind === 'rows';
	const continues = (unit: Block | undefined) =>
		rowUnit &&
		unit !== undefined &&
		(unit as Table).rows[0]!.some((cell) => cell.verticalMerge === 'continue');
	const beside = [level.chains[place.from - 1], level.chains[place.to]].map(ids);
	if (
		chains.some((chain) =>
			chain.slice(shared).some(({ id }) => beside.some((set) => set.has(id))),
		) ||
		continues(level.units[place.from]) ||
		continues(level.units[place.to])
	)
		return 'crossing';
	const locked = (control: ContentControl) =>
		control.kind !== 'group' && isContentControlLocked(control, 'content');
	if ([...place.around, ...common].some(locked)) return 'locked';
	// A section's own children are its items: the new section goes inside one, never beside them.
	if (common.at(-1)?.kind === 'repeatingSection') return 'crossing';
	const used = new Set<string>();
	const add = (control: ContentControl) => used.add(control.id);
	mapBlockLists(model, (list) => (forEachControl(list, add), list));
	forEachControl(blocks, add);
	const control = (kind: ContentControl['kind']): ContentControl => {
		const id = freshControlId(used);
		used.add(id);
		return { id, level: rowUnit ? 'row' : 'block', kind };
	};
	const added = [control('repeatingSection'), control('repeatingSectionItem')];
	const units = level.units.map((unit, index): Block => {
		if (index < place.from || index >= place.to) return unit;
		const chain = level.chains[index]!;
		const next = [...chain.slice(0, shared), ...added, ...chain.slice(shared)];
		if (!rowUnit) return withChain(unit, next);
		return asTable(
			fromTable(unit as Table).map((row) => ({ ...row, props: withChain(row.props ?? {}, next) })),
		);
	});
	return level.replace(units);
}
