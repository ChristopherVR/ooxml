import type { PptxElementAnimation, XmlObject } from '../types';
import { writeOwnedEffectKeys } from './animation-timing-ownership';
import { ownedEffectKeysFor, surgicallyUpdateTimingTree } from './animation-timing-surgical';
import { bookmarkTriggerOf, buildBookmarkSequences } from './animation-write-bookmark-sequence';
import type { IPptxAnimationWriteService } from './animation-write-mappings';
import {
	buildEffectNodesForAnimation,
	buildBuildListXml,
	buildClickGroupNode,
	buildInteractiveSequences,
	buildMainSequenceNode,
	markGroupAutoStart,
} from './animation-write-sequence-builders';
import {
	expandParagraphBuildNode,
	paragraphRangesFor,
	type ParagraphRangesByShape,
	startsOwnClick,
} from './animation-write-paragraph-build';

export type { IPptxAnimationWriteService } from './animation-write-mappings';

/**
 * Service that serializes `PptxElementAnimation[]` into valid OOXML
 * `p:timing` XML structures for writing back to .pptx files.
 */
export class PptxAnimationWriteService implements IPptxAnimationWriteService {
	private nextId: number = 1;

	/**
	 * Build a complete `p:timing` XML object from editor animations.
	 *
	 * When `existingRawTiming` is provided, performs surgical updates on
	 * the existing timing tree rather than regenerating it. This preserves
	 * complex structures (endCondLst, nested sequences, etc.) that would
	 * be destroyed by a full rebuild.
	 *
	 * Falls back to full regeneration when no existing tree is available.
	 *
	 * `paragraphRanges` gives the paragraph steps of each animated shape's text,
	 * keyed by `elementId`: a by-paragraph build is written as one effect per
	 * step, as PowerPoint writes it. Without it such a build is one effect.
	 */
	public buildTimingXml(
		animations: PptxElementAnimation[],
		existingRawTiming: XmlObject | undefined,
		paragraphRanges?: ParagraphRangesByShape,
	): XmlObject | undefined {
		// Filter to animations that have at least one effect
		const validAnimations = animations
			.filter((a) => a.entrance || a.exit || a.emphasis || a.motionPath)
			.sort((a, b) => (a.order ?? 0) - (b.order ?? 0));

		// When an existing timing tree is available, reconcile into it rather
		// than regenerating: a rebuild would drop every structure the typed
		// model does not carry. An EMPTY list still goes down this path, because
		// "the user deleted the effects we added" has to reach the tree too.
		if (existingRawTiming) {
			const cloned = (
				typeof structuredClone === 'function'
					? structuredClone(existingRawTiming)
					: JSON.parse(JSON.stringify(existingRawTiming))
			) as XmlObject;
			return surgicallyUpdateTimingTree(cloned, animations, paragraphRanges);
		}

		if (validAnimations.length === 0) {
			if (animations.some((entry) => entry.afterAnimation !== undefined))
				throw new Error('Cannot edit after-animation without a supported native effect');
			return undefined;
		}

		this.nextId = 1;

		// Separate regular and interactive (onShapeClick) animations
		const bookmarkAnimations = validAnimations.filter((a) => bookmarkTriggerOf(a) !== undefined);
		const regularAnimations = validAnimations.filter(
			(a) => a.trigger !== 'onShapeClick' && bookmarkTriggerOf(a) === undefined,
		);
		const interactiveAnimations = validAnimations.filter(
			(a) => a.trigger === 'onShapeClick' && a.triggerShapeId,
		);

		// Build the animation sequence nodes grouped by trigger
		const { nodes: animationNodes, firstGroupAutoStarts } = this.buildAnimationSequence(
			regularAnimations,
			paragraphRanges,
		);
		if (
			animationNodes.length === 0 &&
			interactiveAnimations.length === 0 &&
			bookmarkAnimations.length === 0
		) {
			return existingRawTiming;
		}

		// Build the root p:timing structure
		const rootParId = this.allocateId();
		const mainSeqId = this.allocateId();

		// PowerPoint gates a click step with a lone `<p:cond delay="indefinite"/>`.
		// A deck whose FIRST effect is "With/After Previous" starts on slide entry
		// instead, which PowerPoint records by also tying the step to the main
		// sequence beginning. Writing only the indefinite gate turned every such
		// deck into a click-gated one on save, so the reloaded file showed a blank
		// slide until the viewer clicked (issue #106).
		if (firstGroupAutoStarts) {
			markGroupAutoStart(animationNodes[0], mainSeqId);
		}

		const mainSeqNode = buildMainSequenceNode(mainSeqId, [...animationNodes]);

		// Build interactive sequence nodes
		const buildNodes = (a: PptxElementAnimation): XmlObject[] =>
			this.buildParagraphStepNodes(a, paragraphRanges);
		const interactiveSeqNodes = [
			...buildInteractiveSequences(interactiveAnimations, this.allocateId.bind(this), buildNodes),
			...buildBookmarkSequences(bookmarkAnimations, buildNodes, this.allocateId.bind(this)),
		];

		// Combine main seq + interactive sequences into the child list
		const seqNodes: XmlObject | XmlObject[] =
			interactiveSeqNodes.length === 0 ? mainSeqNode : [mainSeqNode, ...interactiveSeqNodes];

		const timingXml: XmlObject = {
			'p:tnLst': {
				'p:par': {
					'p:cTn': {
						'@_id': String(rootParId),
						'@_dur': 'indefinite',
						'@_restart': 'never',
						'@_nodeType': 'tmRoot',
						'p:childTnLst': {
							'p:seq': seqNodes,
						},
					},
				},
			},
		};

		// Build the build list for paragraph-level animations
		const buildList = buildBuildListXml(validAnimations);
		if (buildList) {
			timingXml['p:bldLst'] = buildList;
		}

		// Record what this tree owns, exactly as the reconcile path does: on the
		// next save the whole tree is "existing", and without the registry the
		// reconciler could not tell these effects from a deck's own and so could
		// never delete one the user removed.
		writeOwnedEffectKeys(timingXml, ownedEffectKeysFor(validAnimations));

		return timingXml;
	}

	/**
	 * Build animation sequence nodes -- each onClick trigger starts a new
	 * click-group (p:par container), while afterPrevious/withPrevious
	 * animations are nested within the current group.
	 */
	private buildAnimationSequence(
		animations: PptxElementAnimation[],
		paragraphRanges: ParagraphRangesByShape | undefined,
	): {
		nodes: XmlObject[];
		firstGroupAutoStarts: boolean;
	} {
		const clickGroups: XmlObject[][] = [];
		let currentGroup: XmlObject[] = [];
		/** Trigger of the effect that opened the first click group. */
		let firstTrigger: PptxElementAnimation['trigger'];

		for (const anim of animations) {
			const effectNodes = this.buildParagraphStepNodes(anim, paragraphRanges);
			if (effectNodes.length === 0) {
				continue;
			}
			const ranges = paragraphRangesFor(anim, paragraphRanges);

			const trigger = anim.trigger ?? 'onClick';
			firstTrigger ??= trigger;

			effectNodes.forEach((effectNode, index) => {
				// The animation's own trigger opens a click group; a later paragraph
				// step of an "On Click" build waits for a click of its own.
				const opensGroup =
					index === 0
						? trigger === 'onClick' || currentGroup.length === 0
						: ranges !== undefined && startsOwnClick(effectNode);
				if (opensGroup) {
					if (currentGroup.length > 0) {
						clickGroups.push(currentGroup);
					}
					currentGroup = [];
				}
				currentGroup.push(effectNode);
			});
		}

		if (currentGroup.length > 0) {
			clickGroups.push(currentGroup);
		}

		// Wrap each click group in a p:par container
		const nodes = clickGroups.map((group) =>
			buildClickGroupNode(group, this.allocateId.bind(this)),
		);

		return {
			nodes,
			firstGroupAutoStarts: firstTrigger !== undefined && firstTrigger !== 'onClick',
		};
	}

	/** The animation's effect nodes, one per paragraph step for a by-paragraph build. */
	private buildParagraphStepNodes(
		anim: PptxElementAnimation,
		paragraphRanges: ParagraphRangesByShape | undefined,
	): XmlObject[] {
		const effectNodes = buildEffectNodesForAnimation(anim, this.allocateId.bind(this));
		const ranges = paragraphRangesFor(anim, paragraphRanges);
		return ranges
			? effectNodes.flatMap((node) =>
					expandParagraphBuildNode(node, anim.elementId, ranges, this.allocateId.bind(this)),
				)
			: effectNodes;
	}

	private allocateId(): number {
		return this.nextId++;
	}
}
