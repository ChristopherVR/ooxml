// Makes fewer choices of more overlaps than anyone would go through.
import { describeOverlap, type MergeOverlap, type MergeOverlapStep } from './merge-overlap';

/** Several overlaps that are chosen as one, because all of them are too many to go through. */
export interface OverlapGroup {
	overlap: MergeOverlap;
	members: readonly MergeOverlap[];
}
/** How many groups to make of too many overlaps, if they are next to each other. */
const GROUPS = 100;

/** The place that covers two: the same one, or a run of numbered steps such as slides 3 to 5. */
function commonPlace(
	first: readonly MergeOverlapStep[],
	last: readonly MergeOverlapStep[],
): MergeOverlapStep[] {
	const steps: MergeOverlapStep[] = [];
	for (const [at, step] of first.entries()) {
		const other = last[at];
		if (!other || other.kind !== step.kind) break;
		const [from, to] = [step.number, other.to ?? other.number];
		if (step.name === other.name && from === other.number && step.to === other.to) {
			steps.push(step);
			continue;
		}
		if (from !== undefined && to !== undefined && to >= from && step.name === other.name)
			steps.push({ ...step, to });
		break;
	}
	return steps;
}

/** Combines overlaps that follow one another in a part; one side is then taken at all of a group. */
export function groupOverlaps(overlaps: readonly MergeOverlap[]): OverlapGroup[] {
	const size = Math.ceil(overlaps.length / GROUPS);
	const groups: { place: MergeOverlapStep[]; members: MergeOverlap[] }[] = [];
	for (const overlap of overlaps) {
		const group = groups.at(-1);
		const place =
			group && group.members.length < size && group.members[0]!.part === overlap.part
				? commonPlace(group.place, overlap.place)
				: [];
		if (group && place.length) {
			group.place = place;
			group.members.push(overlap);
		} else groups.push({ place: [...overlap.place], members: [overlap] });
	}
	return groups.map(({ place, members }) => {
		if (members.length < 2) return { overlap: members[0]!, members };
		const content = (side: 'base' | 'mine' | 'theirs') => {
			const shown = members.flatMap((member) => member[side] ?? []);
			return shown.length
				? {
						text: shown.map(({ text }) => text).join('\n'),
						properties: shown.flatMap(({ details }) => details ?? []),
					}
				: undefined;
		};
		return {
			members,
			overlap: describeOverlap({
				part: members[0]!.part,
				path: 'group',
				place,
				content: [content('base'), content('mine'), content('theirs')],
				source: members.map(({ id }) => id),
			}),
		};
	});
}
