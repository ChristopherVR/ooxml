/**
 * Keeps a slide's own `p:timing` in step with its shapes when it is saved.
 *
 * The timing a deck was loaded with is written back as it was read. A shape that was deleted, or
 * replaced by a graphic (text converted to SmartArt keeps its `p:cNvPr/@id`), leaves targets there
 * that no longer exist: an effect on a missing `@spid`, or one on a paragraph of something without
 * paragraphs. The editor's own list does not cover them, so this pass works on the tree. An effect
 * goes with the shape it animates; one that a missing shape started stays, and starts on a click.
 *
 * @module services/animation-raw-timing-prune
 */
import type { XmlObject } from '../types';
import type { EffectNodeRef } from './animation-timing-tree';
import {
	appendContainer,
	ensureMainSequence,
	indexEffectNodes,
	maxTimeNodeId,
	removeEffectNode,
} from './animation-timing-tree';
import { buildMainSequenceNode } from './animation-write-sequence-builders';
import { ensureArray, isXmlObject } from './native-animation-helpers';

/** What the timing may still name. */
export interface TimingTargets {
	/** Ids of shapes that were on the slide and are not any more. */
	removed: ReadonlySet<string>;
	/** Ids of what is on the slide without paragraphs of its own (graphic frames, pictures, ...). */
	textless: ReadonlySet<string>;
}

const TIME_LISTS = ['p:childTnLst', 'p:subTnLst'];
const CONDITION_LISTS = ['p:stCondLst', 'p:endCondLst', 'p:prevCondLst', 'p:nextCondLst'];
/** Conditions say when a node plays, not what it plays on. */
const CONDITIONS = [...CONDITION_LISTS, 'p:endSync'];
const TARGETS = ['p:spTgt', 'p14:bmkTgt'];
const BUILDS = ['p:bldP', 'p:bldDgm', 'p:bldOleChart', 'p:bldGraphic'];
const STRUCTURAL = new Set(['tmRoot', 'mainSeq']);
const SEQUENCES = new Set(['mainSeq', 'interactiveSeq']);

/** The time node of a list entry: its own (`p:par`), or its behaviour's or medium's. */
function timeNodeOf(node: XmlObject): XmlObject | undefined {
	for (const holder of [node, node['p:cBhvr'], node['p:cMediaNode']]) {
		if (isXmlObject(holder) && isXmlObject(holder['p:cTn'])) return holder['p:cTn'];
	}
	return undefined;
}

/** What `node` itself plays on: not its conditions, nor the nodes listed inside it. */
function ownTargets(node: XmlObject): XmlObject[] {
	const found: XmlObject[] = [];
	for (const [key, value] of Object.entries(node)) {
		if (TIME_LISTS.includes(key) || CONDITIONS.includes(key)) continue;
		for (const child of ensureArray(value)) {
			if (!isXmlObject(child)) continue;
			if (key === 'p:spTgt') found.push(child);
			else found.push(...ownTargets(child));
		}
	}
	return found;
}

/** Every shape or bookmark target anywhere in `node`. */
function allTargets(node: XmlObject): XmlObject[] {
	return Object.entries(node).flatMap(([key, value]) =>
		ensureArray(value)
			.filter(isXmlObject)
			.flatMap((child) => (TARGETS.includes(key) ? [child] : allTargets(child))),
	);
}

function setList(holder: XmlObject, key: string, entries: readonly XmlObject[]): void {
	if (entries.length === 0) delete holder[key];
	else holder[key] = entries.length === 1 ? entries[0]! : [...entries];
}

/** Drop the entries of a time node list that play on a removed shape. Returns what is left. */
function pruneTimeList(list: XmlObject, removed: ReadonlySet<string>): number {
	let left = 0;
	for (const key of Object.keys(list).filter((name) => !name.startsWith('@_'))) {
		const entries = ensureArray(list[key]).filter(isXmlObject);
		const kept = entries.filter((entry) => {
			if (ownTargets(entry).some((target) => removed.has(String(target['@_spid'])))) return false;
			const cTn = timeNodeOf(entry);
			let emptied = false;
			for (const name of TIME_LISTS) {
				const inner = cTn?.[name];
				if (!cTn || !isXmlObject(inner)) continue;
				if (pruneTimeList(inner, removed) === 0) {
					delete cTn[name];
					emptied ||= name === 'p:childTnLst';
				}
			}
			return !emptied || STRUCTURAL.has(String(cTn?.['@_nodeType']));
		});
		if (kept.length !== entries.length) setList(list, key, kept);
		left += kept.length;
	}
	return left;
}

/** The first effect of every click step, by the step's node. */
function firstEffects(timing: XmlObject): Map<XmlObject, XmlObject> {
	const first = new Map<XmlObject, XmlObject>();
	for (const { cTn, chain } of indexEffectNodes(timing)) {
		const sequence = chain.findIndex(({ node }) =>
			SEQUENCES.has(String(timeNodeOf(node)?.['@_nodeType'])),
		);
		const step = chain[sequence + 1]?.node;
		if (sequence >= 0 && step && !first.has(step)) first.set(step, cTn);
	}
	return first;
}

/** Drop start and end conditions that wait for a time node or a shape that is gone. */
function pruneConditions(root: XmlObject, removed: ReadonlySet<string>): void {
	const ids = new Set<string>();
	const visit = (node: XmlObject, each: (node: XmlObject) => void): void => {
		each(node);
		for (const value of Object.values(node)) {
			for (const child of ensureArray(value)) if (isXmlObject(child)) visit(child, each);
		}
	};
	visit(root, (node) => {
		const cTn = node['p:cTn'];
		if (isXmlObject(cTn) && cTn['@_id'] !== undefined) ids.add(String(cTn['@_id']));
	});
	visit(root, (node) => {
		for (const key of CONDITION_LISTS) {
			const list = node[key];
			if (!isXmlObject(list)) continue;
			const conditions = ensureArray(list['p:cond']).filter(isXmlObject);
			const kept = conditions.filter((condition) => {
				const waitsFor = condition['p:tn'];
				if (allTargets(condition).some((target) => removed.has(String(target['@_spid'])))) {
					return false;
				}
				return !isXmlObject(waitsFor) || ids.has(String(waitsFor['@_val']));
			});
			if (kept.length === conditions.length) continue;
			setList(list, 'p:cond', kept);
			if (kept.length === 0) delete node[key];
		}
	});
}

/**
 * Effects that waited for a click on a shape, or a bookmark, that is gone join the main sequence as
 * On Click steps. Runs after {@link pruneConditions}, which left their sequences without a start.
 * Returns how many steps moved.
 */
function moveUntriggered(timing: XmlObject): number {
	const list = timing['p:tnLst'];
	const holders = isXmlObject(list)
		? [list, ...ensureArray(list['p:par']).map((node) => timeNodeOf(node)?.['p:childTnLst'])]
		: [];
	const steps: XmlObject[] = [];
	for (const holder of holders) {
		if (!isXmlObject(holder)) continue;
		const sequences = ensureArray(holder['p:seq']);
		const kept = sequences.filter((sequence) => {
			const cTn = timeNodeOf(sequence);
			if (cTn?.['@_nodeType'] !== 'interactiveSeq' || 'p:stCondLst' in cTn) return true;
			const children = cTn['p:childTnLst'];
			if (isXmlObject(children)) steps.push(...ensureArray(children['p:par']));
			return false;
		});
		if (kept.length !== sequences.length) setList(holder, 'p:seq', kept);
	}
	if (steps.length === 0) return 0;
	let id = maxTimeNodeId(timing);
	const main = ensureMainSequence(
		timing,
		() => (id += 1),
		(mainId) => buildMainSequenceNode(mainId, []),
	);
	if (!main) return 0;
	const children = isXmlObject(main['p:childTnLst']) ? main['p:childTnLst'] : {};
	main['p:childTnLst'] = children;
	for (const step of steps) {
		const cTn = timeNodeOf(step);
		if (cTn) cTn['p:stCondLst'] = { 'p:cond': { '@_delay': 'indefinite' } };
		const [first] = indexEffectNodes({ 'p:tnLst': { 'p:par': step } });
		if (first) first.cTn['@_nodeType'] = 'clickEffect';
		appendContainer(children, 'p:par', step);
	}
	return steps.length;
}

/** The effects that built a text paragraph by paragraph become one effect on the whole graphic. */
function mergeParagraphSteps(timing: XmlObject, textless: ReadonlySet<string>): void {
	const isStep = (target: XmlObject) =>
		textless.has(String(target['@_spid'])) && ('p:txEl' in target || 'p:bg' in target);
	const seen = new Set<string>();
	for (const ref of indexEffectNodes(timing)) {
		const steps = allTargets(ref.cTn).filter(isStep);
		if (steps.length === 0) continue;
		const key = stepKey(ref, steps[0]!);
		if (seen.has(key)) {
			removeEffectNode(ref);
			continue;
		}
		seen.add(key);
		delete ref.cTn['p:iterate'];
	}
	for (const target of allTargets(timing).filter(isStep)) {
		delete target['p:txEl'];
		delete target['p:bg'];
	}
}

const stepKey = (ref: EffectNodeRef, target: XmlObject): string =>
	[target['@_spid'], ref.presetClass, ref.cTn['@_grpId'] ?? '0'].join(':');

function pruneBuilds(timing: XmlObject, { removed, textless }: TimingTargets): void {
	const list = timing['p:bldLst'];
	if (!isXmlObject(list)) return;
	for (const key of BUILDS) {
		const builds = ensureArray(list[key]).filter(isXmlObject);
		const kept = builds.filter((build) => !removed.has(String(build['@_spid'])));
		if (kept.length !== builds.length) setList(list, key, kept);
	}
	// A graphic frame builds as one object: `p:bldP` is only for text.
	const paragraphs = ensureArray(list['p:bldP']).filter(isXmlObject);
	const graphics = paragraphs.filter((build) => textless.has(String(build['@_spid'])));
	if (graphics.length > 0) {
		setList(
			list,
			'p:bldP',
			paragraphs.filter((build) => !graphics.includes(build)),
		);
		setList(list, 'p:bldGraphic', [
			...ensureArray(list['p:bldGraphic']).filter(isXmlObject),
			...graphics.map((build) => ({
				'@_spid': build['@_spid'],
				'@_grpId': build['@_grpId'] ?? '0',
				'p:bldAsOne': {},
			})),
		]);
	}
	if (!BUILDS.some((key) => key in list)) delete timing['p:bldLst'];
}

/** What {@link pruneRawTiming} made of a slide's timing. */
export interface PrunedTiming {
	/** The same object when nothing had to change; undefined when no time node is left. */
	timing: XmlObject | undefined;
	/** How many steps lost the shape or bookmark that started them, and start on a click now. */
	untriggered: number;
}

/**
 * `timing` without what `targets` rules out. A change is made on a copy, because undo history shares
 * the loaded tree.
 */
export function pruneRawTiming(timing: XmlObject, targets: TimingTargets): PrunedTiming {
	const builds = isXmlObject(timing['p:bldLst']) ? timing['p:bldLst'] : {};
	const affected =
		allTargets(timing).some((target) => {
			const id = String(target['@_spid']);
			return (
				targets.removed.has(id) ||
				(targets.textless.has(id) && ('p:txEl' in target || 'p:bg' in target))
			);
		}) ||
		BUILDS.some((key) =>
			ensureArray(builds[key]).some((build) => {
				const id = String((build as XmlObject)['@_spid']);
				return targets.removed.has(id) || (key === 'p:bldP' && targets.textless.has(id));
			}),
		);
	if (!affected) return { timing, untriggered: 0 };
	const next = structuredClone(timing);
	const clickSteps = [...firstEffects(next)].flatMap(([step, effect]) =>
		effect['@_nodeType'] === 'clickEffect' ? [step] : [],
	);
	mergeParagraphSteps(next, targets.textless);
	const list = next['p:tnLst'];
	if (isXmlObject(list) && pruneTimeList(list, targets.removed) === 0) {
		return { timing: undefined, untriggered: 0 };
	}
	// A step whose click effect is gone still starts on that click, with the effect that is first now.
	const first = firstEffects(next);
	for (const step of clickSteps) {
		const effect = first.get(step);
		if (effect) effect['@_nodeType'] = 'clickEffect';
	}
	pruneConditions(next, targets.removed);
	const untriggered = moveUntriggered(next);
	pruneBuilds(next, targets);
	return { timing: next, untriggered };
}

const NON_VISUAL = /^\w+:nv\w+Pr$/u;

/** Ids of everything in a shape tree, and of what there has no text body. */
export function shapeTreeIds(tree: XmlObject): { all: Set<string>; textless: Set<string> } {
	const all = new Set<string>();
	const textless = new Set<string>();
	const shapes = new Set<string>();
	const visit = (node: XmlObject): void => {
		for (const [key, value] of Object.entries(node)) {
			for (const child of ensureArray(value)) {
				if (!isXmlObject(child)) continue;
				if (NON_VISUAL.test(key)) {
					const props = Object.entries(child).find(([name]) => name.endsWith(':cNvPr'))?.[1];
					const id = isXmlObject(props) ? props['@_id'] : undefined;
					if (id === undefined) continue;
					all.add(String(id));
					(key === 'p:nvSpPr' ? shapes : textless).add(String(id));
				} else if (key.startsWith('p') || key.startsWith('mc:')) {
					visit(child);
				}
			}
		}
	};
	visit(tree);
	// Two things can share an id in a damaged file: a text box among them still has paragraphs.
	for (const id of shapes) textless.delete(id);
	return { all, textless };
}
