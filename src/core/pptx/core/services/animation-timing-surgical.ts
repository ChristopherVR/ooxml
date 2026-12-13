/**
 * Reconcile the editor's animation list into an existing `p:timing` tree.
 *
 * The timing tree is patched, never regenerated. A regenerated tree would drop
 * every structure this app does not model (nested sequences, `p:endCondLst`,
 * `p:iterate`, exclusive containers, text-build sub-targets), and those belong
 * to the deck, not to us. So each authored effect is matched to the existing
 * `p:cTn` that already targets the same shape with the same `@presetClass` and
 * patched in place; only a genuinely new effect creates nodes, and only an
 * effect this editor previously authored (see `animation-timing-ownership`) is
 * ever deleted. The paragraph steps of a by-paragraph build count as one
 * effect (see `animation-timing-paragraph-sets`).
 *
 * @module services/animation-timing-surgical
 */
import type { PptxElementAnimation, XmlObject } from '../types';
import { buildPaintedAnimationChildren } from './animation-paint-template';
import { hasAuthoredAnimationEffect } from './editor-animation-entry';
import {
	applyAfterAnimationBehavior,
	assertAfterAnimationClearSupported,
} from './animation-after-effect-write';
import { getCapturedPreset } from './animation-behavior-captured';
import { resolveDirectionSubtype } from './animation-direction-subtype';
import { DEFAULT_ANIMATION_DURATION_MS } from './editor-animation-entry';
import { reconcileBuildList } from './animation-timing-build-surgical';
import {
	effectOwnershipKey,
	readOwnedEffectKeys,
	writeOwnedEffectKeys,
} from './animation-timing-ownership';
import type { AuthoredPresetClass } from './animation-timing-place';
import {
	insertAuthoredEffect,
	presetNameForClass,
	reorderOwnedGroups,
} from './animation-timing-place';
import { refreshEffectBehaviors } from './animation-timing-surgical-behaviors';
import {
	effectSetMatches,
	indexEffectSets,
	removeEffectSet,
	updateEffectSet,
} from './animation-timing-paragraph-sets';
import { indexEffectNodes, maxTimeNodeId } from './animation-timing-tree';
import { desiredTriggerContainer, triggerContainerOf } from './animation-timing-trigger-container';
import { resolveOoxmlPresetMapping, triggerToNodeType } from './animation-write-mappings';
import { applySoundToEffectCTn } from './animation-write-node-builders';
import { paragraphRangesFor, type ParagraphRangesByShape } from './animation-write-paragraph-build';
import { ensureArray, isXmlObject } from './native-animation-helpers';

/** One effect the editor list asks the timing tree to contain. */
interface DesiredEffect {
	anim: PptxElementAnimation;
	key: string;
	presetClass: AuthoredPresetClass;
	/** Ordinal used to sequence the effects this editor owns. */
	order: number;
}

/** Expand the editor list into one desired effect per populated preset slot. */
function collectDesiredEffects(animations: readonly PptxElementAnimation[]): DesiredEffect[] {
	const desired: DesiredEffect[] = [];
	animations.forEach((anim, index) => {
		const order = anim.order ?? index;
		const add = (presetClass: DesiredEffect['presetClass']): void => {
			desired.push({
				anim,
				key: effectOwnershipKey(anim.elementId, presetClass),
				presetClass,
				order,
			});
		};
		if (anim.entrance && anim.entrance !== 'none') {
			add('entr');
		}
		if (anim.emphasis && anim.emphasis !== 'none') {
			add('emph');
		}
		if (anim.exit && anim.exit !== 'none') {
			add('exit');
		}
		if (anim.motionPath) {
			add('path');
		}
	});
	return desired;
}

/**
 * The `spid:presetClass` keys an animation list claims.
 *
 * The full-rebuild path needs the same registry the reconcile path writes: a
 * tree this app generated from scratch is entirely editor-owned, and without
 * the record the very next save could not tell its own effects from the deck's
 * and would refuse to delete anything.
 */
export function ownedEffectKeysFor(animations: readonly PptxElementAnimation[]): Set<string> {
	return new Set(collectDesiredEffects(animations).map((entry) => entry.key));
}

/**
 * Patch an existing effect node's timing attributes from the editor animation,
 * leaving its structure (behaviour children, end conditions, iteration) alone.
 *
 * Sound is re-derived from the editor entry. An absent sound value clears
 * the sound action; imported sound is seeded into the editor entry at load.
 * Undefined after-animation state preserves native sub-timing; explicit none
 * removes only a recognized whole-shape after-action.
 * (see `mergeNativeSoundIntoEditorAnimations`, which seeds `anim.soundRId`
 * from the deck's own `p:stSnd` at load time precisely so an untouched sound
 * is never mistaken for "no sound" and deleted here).
 */
function updateEffectNodeAttributes(
	cTn: XmlObject,
	anim: PptxElementAnimation,
	presetClass: string,
	shapeId: string,
	allocateId: () => number,
): void {
	const presetName = presetNameForClass(anim, presetClass);
	// Catalogue tokens (`entr.41`) resolve here too, like in the full writer.
	const mapping = presetName
		? resolveOoxmlPresetMapping(presetName, (cls, id) => getCapturedPreset(cls, id)?.defaultSubtype)
		: undefined;
	if (presetName && mapping && mapping.presetClass !== 'path') {
		// Rebuild/retime the behaviours first: it reads the node's current
		// preset, subtype and duration, and writes the subtype it settles on.
		refreshEffectBehaviors(cTn, anim, presetName, mapping, shapeId, allocateId);
		const painted = buildPaintedAnimationChildren(
			anim.nativePaintTemplate,
			{
				presetClass,
				presetId: mapping.presetId,
				requestedSubtype:
					anim.direction === undefined
						? undefined
						: resolveDirectionSubtype(mapping, anim.direction),
				shapeId,
				durationMs: anim.durationMs ?? DEFAULT_ANIMATION_DURATION_MS,
			},
			allocateId,
		);
		if (painted) {
			cTn['p:childTnLst'] = painted;
			if (anim.nativePaintTemplate?.presetSubtype !== undefined) {
				cTn['@_presetSubtype'] = String(anim.nativePaintTemplate.presetSubtype);
			}
		}
		cTn['@_presetID'] = String(mapping.presetId);
		cTn['@_presetClass'] = mapping.presetClass;
	}

	if (anim.durationMs !== undefined) {
		cTn['@_dur'] = String(anim.durationMs);
	}
	if (anim.trigger !== undefined) {
		cTn['@_nodeType'] = triggerToNodeType(anim.trigger);
	}

	const stCondList = cTn['p:stCondLst'];
	if (isXmlObject(stCondList) && anim.delayMs !== undefined) {
		for (const cond of ensureArray(stCondList['p:cond'])) {
			cond['@_delay'] = String(anim.delayMs);
		}
	}

	// Runs BEFORE the sound step: `applyAfterAnimationBehavior` deletes and
	// rebuilds `p:subTnLst` from scratch, which would erase a sound entry
	// written first (see `applySoundToEffectCTn`'s own doc comment).
	if (presetClass !== 'exit' && presetClass !== 'path') {
		applyAfterAnimationBehavior(cTn, anim, shapeId);
	}
	applySoundToEffectCTn(cTn, anim);
}

/**
 * Reconcile `animations` into `rawTiming`, mutating and returning the tree.
 *
 * Adds effects the tree lacks, retimes the ones it already has, deletes the
 * ones this editor previously authored and the list no longer names, and
 * sequences the groups it owns. Effects the editor never touched are left
 * exactly as they were.
 */
export function surgicallyUpdateTimingTree(
	rawTiming: XmlObject,
	animations: PptxElementAnimation[],
	paragraphRanges?: ParagraphRangesByShape,
): XmlObject {
	// After-state-only entries must not create, retime, reorder or take ownership of
	// the deck's effects. Undefined leaves imported native after-state intact.
	const sourceRefs = indexEffectNodes(rawTiming);
	for (const entry of animations.filter((animation) => animation.afterAnimation !== undefined)) {
		if (
			sourceRefs.filter(
				(ref) => ref.spid === entry.elementId && ['entr', 'emph'].includes(ref.presetClass),
			).length > 1
		)
			throw new Error(
				'Cannot edit an ambiguous native after-animation target with multiple effects',
			);
	}
	const explicitClears = new Map(
		animations
			.filter((a) => a.afterAnimation !== undefined && !hasAuthoredAnimationEffect(a))
			.map((a) => [a.elementId, a]),
	);
	const clearRefs = sourceRefs.filter(
		(ref) =>
			ref.spid &&
			explicitClears.has(ref.spid) &&
			(ref.presetClass === 'entr' || ref.presetClass === 'emph'),
	);
	for (const target of explicitClears.keys()) {
		if (!clearRefs.some((ref) => ref.spid === target))
			throw new Error('Cannot edit after-animation without a supported native effect');
		if (clearRefs.filter((ref) => ref.spid === target).length > 1)
			throw new Error(
				'Cannot clear an ambiguous native after-animation target with multiple effects',
			);
	}
	clearRefs.forEach((ref) => assertAfterAnimationClearSupported(ref.cTn));
	clearRefs.forEach((ref) =>
		applyAfterAnimationBehavior(ref.cTn, explicitClears.get(ref.spid!)!, ref.spid!),
	);
	const desired = collectDesiredEffects(animations);
	const previouslyOwned = readOwnedEffectKeys(rawTiming);
	if (desired.length === 0 && previouslyOwned.size === 0) {
		return rawTiming;
	}

	// A by-paragraph build is one node per paragraph step: treat them as one set.
	const sets = indexEffectSets(indexEffectNodes(rawTiming));

	let nextId = maxTimeNodeId(rawTiming) + 1;
	const allocateId = (): number => {
		nextId += 1;
		return nextId - 1;
	};

	const ownedNow = new Set<string>();
	const orderByKey = new Map<string, number>();
	for (const entry of desired) {
		ownedNow.add(entry.key);
		orderByKey.set(entry.key, entry.order);
		const existing = sets.get(entry.key);
		const desiredContainer = desiredTriggerContainer(entry.anim);
		const ranges = paragraphRangesFor(entry.anim, paragraphRanges);
		let groupId: unknown;
		if (
			existing &&
			((desiredContainer !== undefined && desiredContainer !== triggerContainerOf(existing[0]!)) ||
				(entry.anim.sequence !== undefined && !effectSetMatches(existing, ranges)))
		) {
			// The trigger moved the effect to another sequence, or the build now
			// has another number of paragraph steps: rebuild it.
			groupId = existing[0]!.cTn['@_grpId'];
			removeEffectSet(existing);
			sets.delete(entry.key);
		}
		const current = sets.get(entry.key);
		if (current) {
			updateEffectSet(current, entry.anim.elementId, (cTn, spid) =>
				updateEffectNodeAttributes(cTn, entry.anim, entry.presetClass, spid, allocateId),
			);
			continue;
		}
		insertAuthoredEffect({
			rawTiming,
			anim: entry.anim,
			presetClass: entry.presetClass,
			presetName: presetNameForClass(entry.anim, entry.presetClass),
			allocateId,
			paragraphRanges: ranges,
			groupId: groupId === undefined ? undefined : String(groupId),
		});
	}

	for (const key of previouslyOwned) {
		if (ownedNow.has(key)) {
			continue;
		}
		const stale = sets.get(key);
		if (stale) {
			removeEffectSet(stale);
		}
	}

	reorderOwnedGroups(rawTiming, orderByKey);
	writeOwnedEffectKeys(rawTiming, ownedNow);
	// Re-derive `p:bldLst/p:bldP` for any animation whose `sequence` field the
	// editor has set: everything else about this tree is patched in place
	// above, but a build's paragraph-level timing lives in a sibling of
	// `p:tnLst` that the effect-node patching never visits. See
	// `animation-timing-build-surgical` for why an untouched animation's
	// `p:bldP` is never rewritten.
	reconcileBuildList(rawTiming, animations);
	return rawTiming;
}
