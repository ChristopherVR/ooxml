// Overlaps of a merge of shared maps (`merge-values.ts`) that a choice between the versions settles.
import {
	MAX_OVERLAPS,
	chosenSide,
	describeOverlap,
	type MergeChoices,
	type MergeOverlap,
	type MergeOverlapStep,
	type OverlapContent,
} from '../text/merge-overlap';

/** The scalar fields of a JSON value as readable entries, such as `font/bold: true`. */
export function jsonEntries(value: unknown, label = ''): string[] {
	if (value === undefined || value === null) return [];
	if (typeof value !== 'object') return [`${label}: ${String(value)}`];
	return Object.entries(value).flatMap(([key, item]) =>
		jsonEntries(item, label ? `${label}/${key}` : key),
	);
}

export interface NamedOverlap {
	/** The entry it is in. The same entry read twice, in two forms, is one overlap. */
	part: string;
	place: readonly MergeOverlapStep[];
	/** What base, mine and theirs have, and how a preview shows it. */
	versions: readonly [unknown, unknown, unknown];
	show: (version: unknown) => OverlapContent;
}

export class SnapshotOverlaps {
	private readonly byPart = new Map<string, MergeOverlap>();
	private readonly named = new Set<string>();

	constructor(private readonly choices: MergeChoices | undefined) {}

	/** The value of the chosen version, or none and an issue while no version is chosen. */
	settle(overlap: NamedOverlap, issue: string, issues: string[]): { value: unknown } {
		const { part, place, versions, show } = overlap;
		if (this.byPart.size >= MAX_OVERLAPS && !this.byPart.has(part)) {
			issues.push(issue);
			return { value: undefined };
		}
		const known =
			this.byPart.get(part) ??
			describeOverlap({
				part,
				path: '',
				place,
				content: versions.map((version) => (version === undefined ? undefined : show(version))),
				source: versions,
			});
		this.byPart.set(part, known);
		const side = chosenSide(this.choices, known.id);
		if (side) return { value: structuredClone(versions[side === 'mine' ? 1 : 2]) };
		issues.push(issue);
		this.named.add(issue);
		return { value: undefined };
	}

	/** The unresolved result for `issues`, with the overlaps when each issue is one of them. */
	unresolved(issues: readonly string[]) {
		return {
			status: 'unresolved' as const,
			issues,
			...(issues.every((issue) => this.named.has(issue))
				? { overlaps: [...this.byPart.values()] }
				: {}),
		};
	}
}
