/**
 * Keeps a slide's own `p:timing` in step with its shapes when it is saved.
 *
 * The timing a deck was loaded with is written back as it was read. A shape that was deleted, or
 * replaced by a graphic (text converted to SmartArt keeps its `p:cNvPr/@id`), leaves targets there
 * that no longer exist: an effect on a missing `@spid`, or one on a paragraph of something without
 * paragraphs. The editor's own list does not cover them, so this pass works on the tree.
 *
 * @module services/animation-raw-timing-prune
 */
import type { XmlObject } from '../types';
import type { EffectNodeRef } from './animation-timing-tree';
import { indexEffectNodes, removeEffectNode } from './animation-timing-tree';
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
const BUILDS = ['p:bldP', 'p:bldDgm', 'p:bldOleChart', 'p:bldGraphic'];
const STRUCTURAL = new Set(['tmRoot', 'mainSeq']);

/** The time node of a list entry: its own (`p:par`), or its behaviour's or medium's. */
function timeNodeOf(node: XmlObject): XmlObject | undefined {
	for (const holder of [node, node['p:cBhvr'], node['p:cMediaNode']]) {
		if (isXmlObject(holder) && isXmlObject(holder['p:cTn'])) return holder['p:cTn'];
	}
	return undefined;
}

/** Every `p:spTgt` of `node`, without those of the nodes listed inside it. */
function ownTargets(node: XmlObject): XmlObject[] {
	const found: XmlObject[] = [];
	for (const [key, value] of Object.entries(node)) {
		if (TIME_LISTS.includes(key)) continue;
		for (const child of ensureArray(value)) {
			if (!isXmlObject(child)) continue;
			if (key === 'p:spTgt') found.push(child);
			else found.push(...ownTargets(child));
		}
	}
	return found;
}

/** Every `p:spTgt` anywhere in `node`. */
function allTargets(node: XmlObject): XmlObject[] {
	return Object.entries(node).flatMap(([key, value]) =>
		ensureArray(value)
			.filter(isXmlObject)
			.flatMap((child) => (key === 'p:spTgt' ? [child] : allTargets(child))),
	);
}

function setList(holder: XmlObject, key: string, entries: readonly XmlObject[]): void {
	if (entries.length === 0) delete holder[key];
	else holder[key] = entries.length === 1 ? entries[0]! : [...entries];
}

/** Drop the entries of a time node list that need a removed shape. Returns what is left. */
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

/** Drop start and end conditions that wait for a time node that is gone. */
function pruneConditions(root: XmlObject): void {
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
				return !isXmlObject(waitsFor) || ids.has(String(waitsFor['@_val']));
			});
			if (kept.length === conditions.length) continue;
			setList(list, 'p:cond', kept);
			if (kept.length === 0) delete node[key];
		}
	});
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

/**
 * `timing` without what `targets` rules out: the same object when nothing had to change, else a
 * changed copy (undo history shares the loaded tree). Undefined when no time node is left.
 */
export function pruneRawTiming(timing: XmlObject, targets: TimingTargets): XmlObject | undefined {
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
	if (!affected) return timing;
	const next = structuredClone(timing);
	mergeParagraphSteps(next, targets.textless);
	const list = next['p:tnLst'];
	if (isXmlObject(list) && pruneTimeList(list, targets.removed) === 0) return undefined;
	pruneConditions(next);
	pruneBuilds(next, targets);
	return next;
}

const NON_VISUAL = /^\w+:nv\w+Pr$/u;

/** Ids of everything in a shape tree, and of what there has no text body. */
export function shapeTreeIds(tree: XmlObject): { all: Set<string>; textless: Set<string> } {
	const all = new Set<string>();
	const textless = new Set<string>();
	const visit = (node: XmlObject): void => {
		for (const [key, value] of Object.entries(node)) {
			for (const child of ensureArray(value)) {
				if (!isXmlObject(child)) continue;
				if (NON_VISUAL.test(key)) {
					const props = Object.entries(child).find(([name]) => name.endsWith(':cNvPr'))?.[1];
					const id = isXmlObject(props) ? props['@_id'] : undefined;
					if (id === undefined) continue;
					all.add(String(id));
					if (key !== 'p:nvSpPr') textless.add(String(id));
				} else if (key.startsWith('p') || key.startsWith('mc:')) {
					visit(child);
				}
			}
		}
	};
	visit(tree);
	return { all, textless };
}
