import type { Block, HeaderFooterContent, HeaderFooterSlots, SectionProperties } from '../model';
import type { CompareContext } from './context';
import type { SectionAlignment } from './section-align';
import {
	canCompareLinkNeighbours,
	comparePlainLinkNeighbour,
	trackedLinkField,
	type SimpleHeaderFooterLinks,
} from './header-footer-links';
import { compareStory } from './story';
import { compareStoryTextBoxes } from './text-boxes';
import { isAtomicRun } from './tokens';

const KINDS = ['headers', 'footers'] as const;
type StoryKind = (typeof KINDS)[number];
type StorySlot = keyof HeaderFooterSlots;
const SLOTS = ['default', 'first', 'even'] as const satisfies readonly (keyof HeaderFooterSlots)[];

const emptyStory = (context: CompareContext): Block[] => [
	{ type: 'paragraph', id: context.blockId(), runs: [] },
];

function plainStory(content: HeaderFooterContent): boolean {
	return content.blocks.every(
		(block) =>
			block.type === 'paragraph' &&
			(!block.style || block.style === 'Header' || block.style === 'Footer') &&
			!block.numbering &&
			!block.bookmarks?.length &&
			!block.contentControl &&
			block.runs.every(
				(run) =>
					!isAtomicRun(run) && !run.style && !run.link && !run.field && !run.commentIds?.length,
			),
	);
}

function rememberStory(
	slots: HeaderFooterSlots,
	slot: keyof HeaderFooterSlots,
	story: HeaderFooterContent | undefined,
): void {
	if (!story) return;
	switch (slot) {
		case 'default':
			slots.default = story;
			break;
		case 'first':
			slots.first = story;
			break;
		case 'even':
			slots.even = story;
			break;
	}
}

interface StoryUse {
	index: number;
	kind: StoryKind;
	slot: StorySlot;
}

interface StoryPair {
	original: HeaderFooterContent | undefined;
	revised: HeaderFooterContent;
	compareFromEmpty: boolean;
	uses: StoryUse[];
}

function hasRelationshipSidecar(part: string, names: ReadonlySet<string>): boolean {
	const slash = part.lastIndexOf('/');
	return names.has(
		(part.slice(0, slash + 1) + '_rels/' + part.slice(slash + 1) + '.rels').toLowerCase(),
	);
}

/** Match section slots, splitting a shared plain part only if the original stories disagree. */
export function compareHeadersAndFooters(
	original: SectionProperties[] | undefined,
	revised: SectionProperties[] | undefined,
	context: CompareContext,
	partNames: () => ReadonlySet<string> | undefined,
	originalPartNames: () => ReadonlySet<string> | undefined,
	bothEven: boolean,
	unmatchedOriginalStories: ReadonlySet<string>,
	unmatchedRevisedStories: ReadonlySet<string>,
	links: { original: SimpleHeaderFooterLinks; revised: SimpleHeaderFooterLinks },
	alignment?: SectionAlignment,
): { sections: SectionProperties[] | undefined; complete: boolean } {
	const before = original ?? [];
	const after = revised ?? [];
	const pairs = new Map<string, Map<string | null | undefined, StoryPair>>();
	const restored = new Map<number, Partial<Record<StoryKind, HeaderFooterSlots>>>();
	const inheritedBefore: Record<StoryKind, HeaderFooterSlots> = {
		headers: {},
		footers: {},
	};
	const inheritedAfter: Record<StoryKind, HeaderFooterSlots> = {
		headers: {},
		footers: {},
	};
	const canUseEmpty = before.length === 1 && after.length === 1;
	let occupied: Set<string> | undefined;
	const nextIndices = new Map<StoryKind, number>();
	const nextStoryName = (kind: StoryKind) => {
		if (!occupied) {
			const names = partNames();
			if (!names) return undefined;
			occupied = new Set(names);
		}
		const start = nextIndices.get(kind) ?? 1;
		for (let n = start; n <= start + occupied.size; n++) {
			const filename = (kind === 'headers' ? 'header' : 'footer') + 'Compare' + n + '.xml';
			if (
				!occupied.has(('word/' + filename).toLowerCase()) &&
				!occupied.has(('word/_rels/' + filename + '.rels').toLowerCase())
			) {
				occupied.add(('word/' + filename).toLowerCase());
				nextIndices.set(kind, n + 1);
				return 'word/' + filename;
			}
		}
		return undefined;
	};
	const restoreStory = ({ index, kind, slot }: StoryUse, story: HeaderFooterContent) => {
		const byKind = restored.get(index) ?? {};
		const slots = byKind[kind] ?? {};
		rememberStory(slots, slot, story);
		if (kind === 'headers') byKind.headers = slots;
		else byKind.footers = slots;
		restored.set(index, byKind);
	};
	// Each copy of the shared part starts from it (its XML and relationships), so the revised
	// story may hold links and pictures; the original stories, shown deleted, must be plain.
	const canSplit = (groups: StoryPair[], kind: StoryKind): boolean =>
		!!partNames() &&
		groups.every(
			({ original, uses }) =>
				!!original?.partName && plainStory(original) && uses.every((use) => use.kind === kind),
		);

	const linkPair = (a: HeaderFooterContent, b: HeaderFooterContent) => {
		const before = a.partName ? links.original.get(a.partName) : undefined;
		const after = b.partName ? links.revised.get(b.partName) : undefined;
		if (before && after && canCompareLinkNeighbours(before, after, context.granularity))
			return [before, after] as const;
		return undefined;
	};
	const compareLink = ([before, after]: NonNullable<ReturnType<typeof linkPair>>): Block[] => {
		const { paragraph: original, run: oldLink } = before;
		const { paragraph: revised, run: newLink, prefix, suffix } = after;
		const sameLink = oldLink.text === newLink.text && oldLink.link?.href === newLink.link?.href;
		if (sameLink && before.prefix?.text === prefix?.text && before.suffix?.text === suffix?.text)
			return compareStory([original], [revised], context);
		// The unchanged link anchors the neighbours; only a changed link becomes tracked fields.
		const link = sameLink
			? [newLink]
			: [
					...trackedLinkField(context.importRun(oldLink)!, context.revision('delete')),
					...trackedLinkField(newLink, context.revision('insert')),
				];
		const formatRevision = context.paragraphFormat(original, revised);
		return [
			{
				...revised,
				runs: [
					...comparePlainLinkNeighbour(before.prefix, prefix, context),
					...link,
					...comparePlainLinkNeighbour(before.suffix, suffix, context),
				],
				...(formatRevision && { formatRevision }),
			},
		];
	};
	let complete = true;
	// A section only the original has keeps the original's stories, in new parts.
	const carry = (use: StoryUse, story: HeaderFooterContent) => {
		const names = originalPartNames();
		const partName =
			names && story.partName && !hasRelationshipSidecar(story.partName, names)
				? nextStoryName(use.kind)
				: undefined;
		if (partName) restoreStory(use, { ...story, partName });
		else complete = false;
	};
	if (before.length !== after.length) {
		const hasStories = [...before, ...after].some((section) =>
			KINDS.some((kind) => SLOTS.some((slot) => section[kind]?.[slot])),
		);
		if (hasStories)
			context.warn('Headers and footers were kept because the section breaks could not be paired.');
		return { sections: revised, complete: !hasStories };
	}
	for (const [index, section] of after.entries())
		for (const kind of KINDS)
			for (const slot of SLOTS) {
				const a = before[index]?.[kind]?.[slot];
				const b = section[kind]?.[slot];
				const inheritedA = inheritedBefore[kind][slot];
				const inheritedB = inheritedAfter[kind][slot];
				// A section only one document has is not part of the other's inheritance.
				const added = alignment?.added.has(index);
				const carried = alignment?.carried.has(index);
				if (!added) rememberStory(inheritedBefore[kind], slot, a);
				if (!carried) rememberStory(inheritedAfter[kind], slot, b);
				if (!a && !b) continue;
				// A section only the revised document has keeps its stories, as Word does.
				if (added) continue;
				if (carried) {
					if (a) carry({ index, kind, slot }, a);
					continue;
				}
				const enabled =
					slot === 'default' ||
					(slot === 'first' && before[index]?.titlePage && section.titlePage) ||
					(slot === 'even' && bothEven);
				// Word retains an explicit override when resolving the revision in either direction.
				// Compare independent plain copies, leaving unrelated slots and later links untouched.
				const linkedA =
					!a &&
					index > 0 &&
					enabled &&
					inheritedA?.partName &&
					b &&
					((plainStory(inheritedA) && plainStory(b)) || linkPair(inheritedA, b))
						? inheritedA
						: undefined;
				const linkedB =
					!b &&
					index > 0 &&
					enabled &&
					inheritedB?.partName &&
					a &&
					((plainStory(inheritedB) && plainStory(a)) || linkPair(a, inheritedB))
						? inheritedB
						: undefined;
				const blankAllowed = canUseEmpty && enabled;
				const compareFromEmpty = Boolean(blankAllowed && !a && b && plainStory(b));
				if (!b && a?.partName && ((blankAllowed && plainStory(a)) || linkedB)) {
					const partName = nextStoryName(kind);
					if (partName) {
						const hyperlink = linkedB && linkPair(a, linkedB);
						restoreStory(
							{ index, kind, slot },
							{
								partName,
								blocks: hyperlink
									? compareLink(hyperlink)
									: compareStory(a.blocks, linkedB?.blocks ?? emptyStory(context), context),
							},
						);
						continue;
					}
				}
				const source = a ?? linkedA;
				if ((!source?.partName && !compareFromEmpty) || !b?.partName) complete = false;
				if (!b?.partName) continue;
				const groups = pairs.get(b.partName) ?? new Map();
				const use = { index, kind, slot };
				const key = source?.partName ?? (compareFromEmpty ? null : undefined);
				const group = groups.get(key);
				if (group) group.uses.push(use);
				else groups.set(key, { original: source, revised: b, compareFromEmpty, uses: [use] });
				pairs.set(b.partName, groups);
			}
	const compared = new Map<string, Block[]>();
	for (const [partName, bySource] of pairs) {
		const groups = [...bySource.values()];
		const first = groups[0]!;
		if (!first.original?.partName && !first.compareFromEmpty) {
			complete = false;
			continue;
		}
		const kind = first.uses[0]!.kind;
		if (groups.length > 1 && !canSplit(groups, kind)) {
			complete = false;
			continue;
		}
		if (
			unmatchedRevisedStories.has(partName) ||
			groups.some(
				({ original }) => !!original?.partName && unmatchedOriginalStories.has(original.partName),
			)
		) {
			complete = false;
			context.warn(
				'A header or footer with different text in its drawing compatibility fallback was kept as revised.',
			);
			continue;
		}
		if (
			first.original?.partName &&
			groups.length === 1 &&
			(links.original.has(first.original.partName) || links.revised.has(partName))
		) {
			const hyperlink = linkPair(first.original, first.revised);
			if (hyperlink) {
				compared.set(partName, compareLink(hyperlink));
			} else {
				complete = false;
			}
			continue;
		}
		const originalBlocks = first.original?.blocks ?? emptyStory(context);
		const revisedBlocks = first.revised.blocks;
		const onlyUse = first.uses.length === 1 ? first.uses[0] : undefined;
		const directOriginal = onlyUse && before[onlyUse.index]?.[onlyUse.kind]?.[onlyUse.slot];
		const boxes =
			groups.length === 1 && directOriginal && directOriginal === first.original
				? compareStoryTextBoxes(originalBlocks, revisedBlocks, context, compareStory)
				: { original: originalBlocks, revised: revisedBlocks };
		compared.set(partName, compareStory(boxes.original, boxes.revised, context));
		for (const pair of groups.slice(1)) {
			const fresh = nextStoryName(kind);
			if (!fresh || !pair.original) {
				complete = false;
				continue;
			}
			const story = {
				partName: fresh,
				sourcePartName: partName,
				blocks: compareStory(pair.original.blocks, pair.revised.blocks, context),
			};
			for (const use of pair.uses) restoreStory(use, story);
		}
	}
	if (!complete)
		context.warn(
			'Header and footer slots with added, removed or differently shared references were kept as revised.',
		);
	if (!compared.size && !restored.size) return { sections: revised, complete };
	return {
		sections: after.map((section, index) => {
			const copy = { ...section };
			for (const kind of KINDS) {
				const slots = section[kind];
				const removed = restored.get(index)?.[kind];
				if (!slots && !removed) continue;
				const next = { ...slots, ...removed };
				for (const slot of SLOTS) {
					const content = next[slot];
					const blocks = content?.partName && compared.get(content.partName);
					if (content && blocks) next[slot] = { ...content, blocks };
				}
				copy[kind] = next;
			}
			return copy;
		}),
		complete,
	};
}
