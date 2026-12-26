/**
 * `ooxml-core/pptx/designer`: ideas for the arrangement of one slide.
 *
 * Rules read what is on the slide and write plans; each plan is built into ordinary, editable
 * elements in the deck's own theme colours and checked before it is offered. Nothing here touches
 * the network, the DOM or the deck: applying an idea is one edit the caller makes.
 *
 * An entry of its own, so only a viewer whose user opens the Designer pane loads it.
 *
 * @module pptx/designer
 */
import type { PptxElement } from '../core/types';
import { buildDesign, type BuiltDesign } from './build';
import { readSlideFacts, type SlideFacts } from './facts';
import { readDesignPlans } from './provider';
import { rankDesigns } from './rank';
import { coverPlans } from './rules/cover';
import { accent } from './rules/frames';
import { listPlans } from './rules/list';
import { objectPlans } from './rules/object';
import { picturePlans } from './rules/pictures';
import type { DesignIdea, DesignInput, DesignPlan, DesignResult } from './types';

export type {
	DesignerOptions,
	DesignIdeasElement,
	DesignIdeasProvider,
	DesignIdeasRequest,
} from './host';
export { MAX_DESIGN_PICTURES, MIN_PICTURE_SIDE } from './facts';
export { designIdeasRequest } from './request';
export { DESIGN_DECORATION_NAME } from './types';
export type {
	DesignBox,
	DesignDecoration,
	DesignFamily,
	DesignIdea,
	DesignInput,
	DesignPlacement,
	DesignPlan,
	DesignResult,
	NoDesignReason,
} from './types';

/** Most ideas offered for one slide. */
export const MAX_DESIGN_IDEAS = 18;
/** Working time for one slide, ms. Waiting between steps does not count. */
export const DESIGN_TIME_LIMIT_MS = 150;
/** Work done before the page gets a turn, ms. */
const TURN_MS = 8;

export interface SuggestDesignsOptions {
	/** Stops the work: the slide changed or the pane closed. */
	signal?: AbortSignal | undefined;
	limit?: number | undefined;
	timeLimitMs?: number | undefined;
	/** The answer of the host's provider, offered with the built-in ideas. Checked, never trusted. */
	providerPlans?: unknown;
	/** Leave out the built-in ideas. */
	hasOnlyProviderPlans?: boolean | undefined;
	/** The clock and the pause between steps, for tests. */
	now?: (() => number) | undefined;
	pause?: (() => Promise<void>) | undefined;
}

const nextTurn = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));

/** Every plan of the rules, the first colour's first. Lazy, so that a time limit skips the rest. */
function* builtInPlans(facts: SlideFacts): Generator<DesignPlan> {
	const colors = facts.input.hasColorVariants ? [1, 2, 3, 4, 5, 6] : [1];
	for (const index of colors) {
		for (const rule of [coverPlans, listPlans, picturePlans, objectPlans]) {
			for (const plan of rule(facts, accent(index))) {
				// A plan without that colour would only repeat the first one.
				if (index === 1) yield plan;
				else if (plan.decorate?.some(({ fill }) => fill.scheme === `accent${index}`)) {
					yield { ...plan, variant: `${plan.variant}-accent${index}` };
				}
			}
		}
	}
}

/** Ideas for the slide, best first, or the reason there are none. */
export async function suggestDesigns(
	input: DesignInput,
	options: SuggestDesignsOptions = {},
): Promise<DesignResult> {
	const { signal, timeLimitMs = DESIGN_TIME_LIMIT_MS, now = () => performance.now() } = options;
	const { limit = MAX_DESIGN_IDEAS, pause = nextTurn } = options;
	if (signal?.aborted) return { ideas: [], reason: 'stopped', isPartial: true };
	const facts = readSlideFacts(input);
	if (typeof facts === 'string') return { ideas: [], reason: facts, isPartial: false };
	const designs: BuiltDesign[] = [];
	let worked = 0;
	let turn = now();
	let isPartial = false;
	const plans = function* (): Generator<DesignPlan> {
		yield* readDesignPlans(options.providerPlans);
		if (!options.hasOnlyProviderPlans) yield* builtInPlans(facts);
	};
	for (const plan of plans()) {
		const design = buildDesign(facts, plan);
		if (design) designs.push(design);
		const spent = now() - turn;
		if (worked + spent >= timeLimitMs) {
			isPartial = true;
			break;
		}
		if (spent >= TURN_MS) {
			worked += spent;
			await pause();
			if (signal?.aborted) return { ideas: [], reason: 'stopped', isPartial: true };
			turn = now();
		}
	}
	const ideas = rankDesigns(designs, facts, {
		limit: Math.min(limit, MAX_DESIGN_IDEAS),
		perFamily: input.hasColorVariants ? 6 : 3,
	});
	if (ideas.length === 0) return { ideas, reason: isPartial ? 'stopped' : 'noFit', isPartial };
	return { ideas, isPartial };
}

/**
 * The slide's elements with the idea applied: the shapes it adds get ids from `createId`. Replace
 * the slide's elements with the result in one undoable edit, and only while the slide still is the
 * one the idea was made for. A pane that stays open should keep offering ideas for the slide as it
 * was before its first pick, so that picking another idea never crops a picture twice.
 */
export function applyDesignIdea(idea: DesignIdea, createId: () => string): PptxElement[] {
	const added = new Set(idea.addedIds);
	return idea.elements.map((element) =>
		added.has(element.id) ? { ...element, id: createId() } : element,
	);
}
