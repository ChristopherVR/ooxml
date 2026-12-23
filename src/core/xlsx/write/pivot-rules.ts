// The conditional formatting rules of PivotTables on save. A report names each of its rules by
// priority, and an edit can renumber every rule of the sheet, so a rule keeps the number the file's
// report knows it by (`ConditionalRule.pivot`), and the report is given the new numbers with it.
import { NS, children, elements, first, parseXml, type XmlElement } from '../../xml/index';
import { isX14IconRule } from '../conditional-icons';
import type { ConditionalFormat, ConditionalRule, Worksheet } from '../model';
import { descendants, numAttr } from '../read/xml-util';

export interface WrittenRules {
	/** The formats to write: each holds rules of reports only (`pivot` set) or none. */
	formats: readonly ConditionalFormat[];
	/** The new priorities of the rules kept in the `x14` extension, by the ones they have there. */
	kept: ReadonlyMap<number, number>;
	/** The new priorities of the rules a report can name, by the old ones and by their ids. */
	links: ReadonlyMap<number | string, number>;
}

/** The `x14` rules that stay in the extension as read. */
const keptRules = (sheet: Worksheet): { at: number; id: string }[] =>
	(sheet.preserved.get('extLst') ?? [])
		.filter((xml) => xml.includes('conditionalFormattings'))
		.flatMap((xml) => descendants(parseXml(xml).documentElement, 'cfRule', NS.x14))
		.map((rule) => ({ at: numAttr(rule, 'priority') ?? 0, id: rule.getAttribute('id') ?? '' }))
		.filter(({ at }) => at > 0);

/** The rules of `sheet` as they are saved. The rules of the model are never changed here. */
export function writtenRules(sheet: Worksheet): WrittenRules {
	const { conditionalFormats: formats } = sheet;
	if (
		!sheet.carriedPivots?.length &&
		!formats.some(({ rules }) => rules.some((rule) => rule.pivot !== undefined))
	)
		return { formats, kept: new Map(), links: new Map() };
	const extension = keptRules(sheet);
	const order: { at: number; rule?: ConditionalRule }[] = [
		...formats.flatMap(({ rules }) => rules.map((rule) => ({ at: rule.priority, rule }))),
		...[...new Set(extension.map(({ at }) => at))].map((at) => ({ at })),
	].sort((a, b) => a.at - b.at);
	// A rule added or moved here can have taken the number of a kept one: a report could then mean
	// either, so every rule gets its own number and the order stays.
	const clash = new Set(order.map(({ at }) => at)).size < order.length;
	const numbers = new Map<ConditionalRule, number>();
	const kept = new Map<number, number>();
	let last = 0;
	for (const { at, rule } of order) {
		last = clash ? Math.max(last + 1, at) : at;
		if (rule) numbers.set(rule, last);
		else kept.set(at, last);
	}
	const links = new Map<number | string, number>(kept);
	for (const { at, id } of extension) if (id) links.set(id, kept.get(at)!);
	// A room can bring the rules to a workbook that does not have the report.
	const reports = sheet.partName !== undefined || !!sheet.pivotTables?.length;
	const written = formats.flatMap(({ ranges, rules }) => {
		const own: ConditionalRule[] = [];
		const others: ConditionalRule[] = [];
		for (const rule of rules) {
			const next = { ...rule, priority: numbers.get(rule)! };
			// One rule per link: a copy is a rule of its own. The extension cannot take a link over.
			if (
				!reports ||
				rule.pivot === undefined ||
				links.has(rule.pivot) ||
				(rule.type === 'iconSet' && isX14IconRule(rule))
			) {
				delete next.pivot;
				others.push(next);
				continue;
			}
			links.set(rule.pivot, next.priority);
			if (rule.type === 'dataBar' && rule.extensionId) links.set(rule.extensionId, next.priority);
			own.push(next);
		}
		return [own, others].flatMap((list) => (list.length ? [{ ranges, rules: list }] : []));
	});
	return { formats: written, kept, links };
}

/**
 * Gives the rules a report names in its definition (`root`) their new priorities, and takes out the
 * names of rules that are gone: another rule could have their number now. Returns whether anything
 * changed.
 */
export function relinkPivotRules(root: XmlElement, links: WrittenRules['links']): boolean {
	const extensions = elements(first(root, 'extLst', NS.x) ?? parseXml('<x/>').documentElement);
	let changed = false;
	for (const [owner, ns] of [
		[root, NS.x],
		...extensions.map((ext) => [first(ext, 'pivotTableDefinition', NS.x14), NS.x14] as const),
	] as const) {
		const list = first(owner, 'conditionalFormats', ns);
		if (!list) continue;
		for (const link of children(list, 'conditionalFormat', ns)) {
			const old = numAttr(link, 'priority');
			const now = links.get(old ?? link.getAttribute('id') ?? '');
			if (now === undefined) {
				list.removeChild(link);
				changed = true;
			} else if (old !== undefined && old !== now) {
				link.setAttribute('priority', String(now));
				changed = true;
			}
		}
		const count = children(list, 'conditionalFormat', ns).length;
		if (!count) list.parentNode?.removeChild(list);
		else if (changed && list.hasAttribute('count')) list.setAttribute('count', String(count));
	}
	return changed;
}
