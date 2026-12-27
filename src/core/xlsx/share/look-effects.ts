// The format scheme of a theme as checked data, by the grammar that carries shapes: a peer's own
// markup is never taken.
import {
	drawingThemeFormatSchemeXml,
	parseThemeFormatScheme,
	type ThemeFormatScheme,
} from '../../drawingml/format-scheme';
import { parseXml } from '../../xml/index';
import { isTree, type Tree, treeOf, treeXml } from './shape-tree';

const RULE = 'fmtScheme';
const trees = new WeakMap<ThemeFormatScheme, { tree: Tree | undefined }>();

/** The scheme as data; undefined when something of it cannot travel. */
export function effectsTree(scheme: ThemeFormatScheme): Tree | undefined {
	let known = trees.get(scheme);
	if (!known) {
		const tree = treeOf(parseXml(drawingThemeFormatSchemeXml(scheme)).documentElement, RULE);
		trees.set(scheme, (known = { tree: isTree(tree, RULE) ? tree : undefined }));
	}
	return known.tree;
}

export function effectsOf(raw: unknown): ThemeFormatScheme | undefined {
	return isTree(raw, RULE)
		? parseThemeFormatScheme(parseXml(treeXml(raw, true)).documentElement)
		: undefined;
}
