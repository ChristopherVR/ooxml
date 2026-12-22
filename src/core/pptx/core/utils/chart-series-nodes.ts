/**
 * Lines the `c:ser` nodes of a chart part up with chart data by `c:idx`, for the object-tree
 * writers, which write series by position. The data may list the series in another order than the
 * part: a save that joined chart groups reorders it, and a peer writes that data into the file it
 * loaded before.
 *
 * @module utils/chart-series-nodes
 */
import type { XmlObject } from '../types';
import { orderWithinGroups } from './chart-series-order';

const listOf = (value: unknown): XmlObject[] =>
	(Array.isArray(value) ? value : [value]).filter(
		(item): item is XmlObject => !!item && typeof item === 'object',
	);

/**
 * Orders the series nodes of each chart group of `plotArea` as `indexes`, the `c:idx` of each data
 * series, lists them, and drops the nodes of series the data no longer has. Returns the position
 * in the data of each series as the part now lists them (new series last), or `undefined`, leaving
 * the tree alone, when the indexes do not identify every known series.
 */
export function alignChartSeriesNodes(
	plotArea: XmlObject,
	indexes: readonly (number | undefined)[],
	getLocalName: (key: string) => string,
): number[] | undefined {
	const containers = Object.keys(plotArea)
		.filter((key) => getLocalName(key).endsWith('Chart'))
		.flatMap((key) => listOf(plotArea[key]))
		.map((container) => {
			const key = Object.keys(container).find((name) => getLocalName(name) === 'ser');
			const nodes = key === undefined ? [] : listOf(container[key]);
			return { container, key, nodes };
		});
	const indexOf = (node: XmlObject): number => {
		const key = Object.keys(node).find((name) => getLocalName(name) === 'idx');
		const value = key === undefined ? undefined : (node[key] as XmlObject)['@_val'];
		return value === undefined ? NaN : Number(value);
	};
	const groups = containers.map(({ nodes }) => nodes.map(indexOf));
	const order = orderWithinGroups(groups, indexes);
	if (!order) return undefined;
	const position = new Map(indexes.map((index, at) => [index, at]));
	for (const { container, key, nodes } of containers) {
		if (key === undefined) continue;
		const kept = nodes
			.filter((node) => position.has(indexOf(node)))
			.sort((a, b) => position.get(indexOf(a))! - position.get(indexOf(b))!);
		if (kept.length === nodes.length && kept.every((node, at) => node === nodes[at])) continue;
		if (kept.length === 0) delete container[key];
		else container[key] = kept.length === 1 ? kept[0] : kept;
	}
	return order;
}
