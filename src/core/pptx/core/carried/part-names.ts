/**
 * Rename the parts a model names: in `...Path` fields, in the values and keys of the picture maps
 * of a diagram, in the target of an object and in the sound of an action.
 *
 * @module core/carried/part-names
 */
import { relativePartTarget } from '../../../opc/clone-part-graph';
import { remapPartPaths } from '../core/builders/duplicate-slide-parts';
import { olePartPath } from '../core/runtime/save-shape-xml-ole';
import type { PptxElement } from '../types';
import { isMarkupField } from './format';

type Fields = Record<string, unknown>;

/** Text a person typed can look like a part name; markup has no part names. */
const NOT_NAMES = /^(?:text|title|name|altText|notes|children|raw.*|.*xml)$/iu;

function rename(
	value: unknown,
	names: ReadonlyMap<string, string>,
	isStale: (part: string) => boolean,
	seen: WeakSet<object>,
): void {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value) || seen.has(value))
		return;
	seen.add(value);
	const record = value as Fields;
	const isList = Array.isArray(value);
	for (const [key, child] of Object.entries(record)) {
		if (!isList && NOT_NAMES.test(key)) continue;
		if (typeof child === 'string') {
			const name = names.get(child);
			if (name !== undefined) record[key] = name;
			else if (!isList && isStale(child)) {
				delete record[key];
				continue;
			}
		} else rename(child, names, isStale, seen);
		const renamed = isList ? undefined : names.get(key);
		if (renamed === undefined) continue;
		record[renamed] = record[key];
		delete record[key];
	}
}

/**
 * Give `element`, whose relationship source is `source`, the names in `names`, in place. A name for
 * which `isStale` holds and that has no new one is taken off. `targets` writes a new name where the
 * model keeps a relationship target. A group's children are left to the caller.
 */
export function renameParts(
	element: PptxElement,
	source: string,
	names: ReadonlyMap<string, string>,
	targets: (part: string) => string,
	isStale: (part: string) => boolean = () => false,
): void {
	const own = (target: string): string | undefined => names.get(olePartPath(source, target));
	const ole = element.type === 'ole' && !element.isLinked ? element : undefined;
	const object = ole?.oleTarget === undefined ? undefined : own(ole.oleTarget);
	for (const action of [element.actionClick, element.actionHover]) {
		const sound = action?.soundPath === undefined ? undefined : own(action.soundPath);
		if (action && sound !== undefined) action.soundPath = targets(sound);
	}
	// Knows the workbook of a chart, which is named relative to the chart.
	remapPartPaths(element.type === 'group' ? { ...element, children: [] } : element, names);
	rename(element, names, isStale, new WeakSet());
	if (ole && object !== undefined) ole.oleTarget = targets(object);
}

export const rootedTarget = (part: string): string => `/${part}`;
export const relativeTarget =
	(from: string) =>
	(part: string): string =>
		relativePartTarget(from, part);

/** Take the fingerprint of the package a picture is in off `value` and everything in it. */
export function forgetPackage(value: unknown): void {
	if (typeof value !== 'object' || value === null || ArrayBuffer.isView(value)) return;
	delete (value as { packageFingerprint?: unknown }).packageFingerprint;
	for (const [key, child] of Object.entries(value)) if (!isMarkupField(key)) forgetPackage(child);
}
