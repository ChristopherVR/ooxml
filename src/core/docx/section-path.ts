// The nodes of custom XML a bound repeating section repeats, and the bindings of the controls in its
// items. Loaded only with a repeating section.
import { parseXPath, type Binding, type BindingPath } from './binding-path';

/**
 * The path of the nodes a repeating section repeats, one per item: the last step names them all, so
 * it has no index and no attribute.
 */
export function sectionPath(binding: Binding): BindingPath | undefined {
	const path = parseXPath(binding);
	if (!path || path.attribute || path.steps.length < 2) return undefined;
	return /\[\d+\]$/.test(binding.xpath) || binding.xpath.endsWith('text()') ? undefined : path;
}

/**
 * Which of a section's nodes `binding` is in (1 for the first), `undefined` for a node outside them,
 * `'unknown'` for a path of the same store that cannot be followed.
 */
export function nodeWithin(
	section: Binding,
	path: BindingPath,
	binding: Binding,
): number | 'unknown' | undefined {
	if (binding.storeItemId.toLowerCase() !== section.storeItemId.toLowerCase()) return undefined;
	const other = parseXPath(binding);
	if (!other) return 'unknown';
	const last = path.steps.length - 1;
	const same = path.steps.every((step, depth) => {
		const at = other.steps[depth];
		return (
			at !== undefined &&
			at.name === step.name &&
			(binding.prefixes.get(at.prefix) ?? '') === (section.prefixes.get(step.prefix) ?? '') &&
			(depth === last || at.index === step.index)
		);
	});
	return same ? other.steps[last]!.index : undefined;
}

/** `binding`'s XPath with the section's node (step `path.steps.length`) numbered `index`. */
export function xpathInNode(xpath: string, path: BindingPath, index: number): string {
	const parts = xpath.split('/');
	const at = path.steps.length;
	parts[at] = `${parts[at]!.replace(/\[\d+\]$/, '')}[${index}]`;
	return parts.join('/');
}
