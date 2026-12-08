import type { Block, HeaderFooterContent, HeaderFooterSlots, SectionProperties } from '../model';
import type { CompareContext } from './context';
import { compareStory } from './story';
import { isAtomicRun } from './tokens';

const KINDS = ['headers', 'footers'] as const;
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
			block.runs.every((run) => !isAtomicRun(run) && !run.style && !run.commentIds?.length),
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

interface StoryPair {
	original: HeaderFooterContent | undefined;
	revised: HeaderFooterContent;
	ambiguous: boolean;
	compareFromEmpty?: boolean;
}

/** Match explicit section slots; a shared revised part cannot hold conflicting changes. */
export function compareHeadersAndFooters(
	original: SectionProperties[] | undefined,
	revised: SectionProperties[] | undefined,
	context: CompareContext,
	partNames: () => ReadonlySet<string> | undefined,
	bothEven: boolean,
): { sections: SectionProperties[] | undefined; complete: boolean } {
	const before = original ?? [];
	const after = revised ?? [];
	const pairs = new Map<string, StoryPair>();
	const restored = new Map<number, Partial<Record<(typeof KINDS)[number], HeaderFooterSlots>>>();
	const inheritedBefore: Record<(typeof KINDS)[number], HeaderFooterSlots> = {
		headers: {},
		footers: {},
	};
	const inheritedAfter: Record<(typeof KINDS)[number], HeaderFooterSlots> = {
		headers: {},
		footers: {},
	};
	const canUseEmpty = before.length === 1 && after.length === 1;
	let occupied: Set<string> | undefined;
	const nextStoryName = (kind: (typeof KINDS)[number]) => {
		if (!occupied) {
			const names = partNames();
			if (!names) return undefined;
			occupied = new Set(names);
		}
		for (let n = 1; n <= occupied.size + 1; n++) {
			const filename = (kind === 'headers' ? 'header' : 'footer') + 'Compare' + n + '.xml';
			if (
				!occupied.has(('word/' + filename).toLowerCase()) &&
				!occupied.has(('word/_rels/' + filename + '.rels').toLowerCase())
			) {
				occupied.add(('word/' + filename).toLowerCase());
				return 'word/' + filename;
			}
		}
		return undefined;
	};
	let complete = true;
	if (before.length !== after.length) {
		const hasStories = [...before, ...after].some((section) =>
			KINDS.some((kind) => SLOTS.some((slot) => section[kind]?.[slot])),
		);
		if (hasStories)
			context.warn('Headers and footers were kept because the section counts differ.');
		return { sections: revised, complete: !hasStories };
	}
	for (const [index, section] of after.entries())
		for (const kind of KINDS)
			for (const slot of SLOTS) {
				const a = before[index]?.[kind]?.[slot];
				const b = section[kind]?.[slot];
				const inheritedA = inheritedBefore[kind][slot];
				const inheritedB = inheritedAfter[kind][slot];
				rememberStory(inheritedBefore[kind], slot, a);
				rememberStory(inheritedAfter[kind], slot, b);
				if (!a && !b) continue;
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
					plainStory(inheritedA) &&
					plainStory(b)
						? inheritedA
						: undefined;
				const linkedB =
					!b &&
					index > 0 &&
					enabled &&
					inheritedB?.partName &&
					a &&
					plainStory(inheritedB) &&
					plainStory(a)
						? inheritedB
						: undefined;
				const blankAllowed = canUseEmpty && enabled;
				const compareFromEmpty = Boolean(blankAllowed && !a && b && plainStory(b));
				if (!b && a?.partName && ((blankAllowed && plainStory(a)) || linkedB)) {
					const partName = nextStoryName(kind);
					if (partName) {
						const byKind = restored.get(index) ?? {};
						const slots = byKind[kind] ?? {};
						slots[slot] = {
							partName,
							blocks: compareStory(a.blocks, linkedB?.blocks ?? emptyStory(context), context),
						};
						byKind[kind] = slots;
						restored.set(index, byKind);
						continue;
					}
				}
				const source = a ?? linkedA;
				if ((!source?.partName && !compareFromEmpty) || !b?.partName) complete = false;
				if (!b?.partName) continue;
				const pair = pairs.get(b.partName);
				if (pair) {
					if (
						pair.original?.partName !== source?.partName ||
						(pair.compareFromEmpty ?? false) !== compareFromEmpty
					)
						pair.ambiguous = true;
				} else
					pairs.set(b.partName, {
						original: source,
						revised: b,
						ambiguous: false,
						compareFromEmpty,
					});
			}
	const compared = new Map<string, Block[]>();
	for (const [partName, pair] of pairs) {
		if ((!pair.original?.partName && !pair.compareFromEmpty) || pair.ambiguous) {
			complete = false;
			continue;
		}
		compared.set(
			partName,
			compareStory(pair.original?.blocks ?? emptyStory(context), pair.revised.blocks, context),
		);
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
