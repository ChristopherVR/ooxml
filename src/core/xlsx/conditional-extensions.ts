import { NS, buildXml, children, elements, first, parseXml, type XmlElement } from '../xml/index';
import { isX14IconSet } from './conditional-icons';
import type { CfvoThreshold, ConditionalFormat, ConditionalRule, Worksheet } from './model';
import { formatRange } from './address';
import { readExtendedConditionalFormula } from './read/conditional';
import { parseSqref } from './read/sheet-props';
import { boolAttr, descendants, selfContainedXml, numAttr } from './read/xml-util';
import { el, escapeText, inlineFragment } from './write/xml-out';

const URI = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';

/** Project preserved standalone formulas for print evaluation against the base rules. */
export function extendedConditionalFormulas(sheet: Worksheet): ConditionalFormat[] {
	const formats: ConditionalFormat[] = [];
	for (const xml of sheet.preserved.get('extLst') ?? []) {
		if (!xml.includes('conditionalFormattings')) continue;
		const root = parseXml(xml).documentElement;
		for (const group of descendants(root, 'conditionalFormatting', NS.x14)) {
			const ranges = parseSqref(first(group, 'sqref', NS.xm)?.textContent ?? undefined);
			if (!ranges.length) continue;
			const rules = children(group, 'cfRule', NS.x14)
				.map(readExtendedConditionalFormula)
				.filter((rule) => rule !== undefined);
			if (rules.length) formats.push({ ranges, rules });
		}
	}
	return formats;
}

/** Keep typed edits authoritative without downgrading untouched automatic limits. */
function writeSettings(
	node: XmlElement,
	rule: Extract<ConditionalRule, { type: 'dataBar' }>,
): void {
	const bar = first(node, 'dataBar', NS.x14);
	if (!bar) return;
	if (rule.minLength !== undefined) bar.setAttribute('minLength', String(rule.minLength));
	if (rule.maxLength !== undefined) bar.setAttribute('maxLength', String(rule.maxLength));
	const thresholds = children(bar, 'cfvo', NS.x14);
	for (const [index, threshold] of [rule.min, rule.max].entries()) {
		const target = thresholds[index];
		if (!target) continue;
		const oldType = target.getAttribute('type');
		if (
			(oldType === 'autoMin' && threshold.type === 'min') ||
			(oldType === 'autoMax' && threshold.type === 'max')
		)
			continue;
		target.setAttribute('type', threshold.type);
		const formula = first(target, 'f', NS.xm);
		if (threshold.value === undefined) {
			if (formula) target.removeChild(formula);
		} else {
			const value = formula ?? target.ownerDocument.createElementNS(NS.xm, 'xm:f');
			value.textContent = threshold.value;
			if (!formula) target.appendChild(value);
		}
	}
}

/**
 * A rule with an icon set of Excel 2010, which it keeps only here. One with its own choice of icons
 * or a formula that decides whether it shows is not modelled and stays as it is.
 */
function readIconRule(node: XmlElement): ConditionalRule | undefined {
	const set = first(node, 'iconSet', NS.x14);
	const iconSet = set?.getAttribute('iconSet') ?? undefined;
	const priority = numAttr(node, 'priority') ?? 0;
	// The formats of a PivotTable belong to its report.
	if (boolAttr(node.parentNode as XmlElement | null, 'pivot')) return undefined;
	if (!set || !isX14IconSet(iconSet) || priority <= 0 || elements(node).length > 1)
		return undefined;
	const cfvos = children(set, 'cfvo', NS.x14);
	if (
		boolAttr(set, 'custom') ||
		cfvos.length !== Number(iconSet![0]) ||
		cfvos.length !== elements(set).length ||
		cfvos.some((cfvo) => elements(cfvo).some((child) => child.localName !== 'f'))
	)
		return undefined;
	return {
		type: 'iconSet',
		iconSet: iconSet!,
		priority,
		thresholds: cfvos.map((cfvo) => {
			const value = first(cfvo, 'f', NS.xm)?.textContent;
			return {
				type: (cfvo.getAttribute('type') ?? 'num') as CfvoThreshold['type'],
				...(value ? { value } : {}),
				...(boolAttr(cfvo, 'gte') === false ? { gte: false } : {}),
			};
		}),
		...(boolAttr(set, 'reverse') ? { reverse: true } : {}),
		...(boolAttr(set, 'showValue') === false ? { showValue: false } : {}),
		...(boolAttr(node, 'stopIfTrue') ? { stopIfTrue: true } : {}),
	};
}

const iconRuleXml = (rule: Extract<ConditionalRule, { type: 'iconSet' }>): string =>
	el(
		'x14:cfRule',
		{
			'xmlns:x14': NS.x14,
			'xmlns:xm': NS.xm,
			type: 'iconSet',
			priority: rule.priority,
			stopIfTrue: rule.stopIfTrue || undefined,
		},
		el(
			'x14:iconSet',
			{
				iconSet: rule.iconSet,
				showValue: rule.showValue === false ? false : undefined,
				reverse: rule.reverse || undefined,
			},
			rule.thresholds
				.map(({ type, value, gte }) =>
					el(
						'x14:cfvo',
						{ type, gte: gte === false ? false : undefined },
						value === undefined ? '' : `<xm:f>${escapeText(value)}</xm:f>`,
					),
				)
				.join(''),
		),
	);

/** Move x14 data-bar records and icon rules into the rule model; leave other extensions intact. */
export function readConditionalExtensions(sheet: Worksheet): void {
	const rules = new Map<string, Extract<ConditionalRule, { type: 'dataBar' }>>();
	for (const format of sheet.conditionalFormats)
		for (const rule of format.rules)
			if (rule.type === 'dataBar' && rule.extensionId) rules.set(rule.extensionId, rule);
	const kept: string[] = [];
	for (const xml of sheet.preserved.get('extLst') ?? []) {
		const doc = parseXml(xml);
		let changed = false;
		for (const node of descendants(doc.documentElement, 'cfRule', NS.x14)) {
			const parent = node.parentNode;
			const type = node.getAttribute('type');
			const icons = type === 'iconSet' ? readIconRule(node) : undefined;
			const rule = rules.get(node.getAttribute('id') ?? '');
			if (icons) {
				const group = parent as XmlElement | null;
				const sqref = group && first(group, 'sqref', NS.xm)?.textContent;
				const ranges = parseSqref(sqref ?? undefined);
				if (!ranges.length) continue;
				sheet.conditionalFormats.push({ ranges, rules: [icons] });
			} else {
				if (!rule || type !== 'dataBar') continue;
				rule.extensionXml = selfContainedXml(node);
				const bar = first(node, 'dataBar', NS.x14);
				if (bar) {
					rule.minLength = numAttr(bar, 'minLength') ?? 10;
					rule.maxLength = numAttr(bar, 'maxLength') ?? 90;
				}
			}
			parent?.removeChild(node);
			if (parent && !elements(parent).some((e) => e.localName === 'cfRule')) {
				const collection = parent.parentNode;
				collection?.removeChild(parent);
				if (collection && !elements(collection).length) {
					const ext = collection.parentNode;
					ext?.removeChild(collection);
					if (ext && !elements(ext).length) ext.parentNode?.removeChild(ext);
				}
			}
			changed = true;
		}
		if (!changed) kept.push(xml);
		else if (elements(doc.documentElement).length) kept.push(buildXml(doc));
	}
	if (kept.length) sheet.preserved.set('extLst', kept);
	else sheet.preserved.delete('extLst');
}

/** Excel 2007 fallback percentages for the linked full-width Excel 2010 bar. */
export function dataBarBaseLengths(rule: Extract<ConditionalRule, { type: 'dataBar' }>) {
	if (!rule.extensionId || !rule.extensionXml)
		return { minLength: rule.minLength, maxLength: rule.maxLength };
	const lengths = dataBarLengths(rule);
	return lengths.minLength === 0 && lengths.maxLength === 100
		? { minLength: 10, maxLength: 90 }
		: lengths;
}

/** Resolve logical percentages once for both layout and the legacy fallback writer. */
export function dataBarLengths(
	rule: Extract<ConditionalRule, { type: 'dataBar' }>,
	node?: XmlElement,
) {
	const bar =
		node ??
		(rule.extensionXml
			? first(parseXml(rule.extensionXml).documentElement, 'dataBar', NS.x14)
			: undefined);
	return {
		minLength: rule.minLength ?? numAttr(bar, 'minLength') ?? 10,
		maxLength: rule.maxLength ?? numAttr(bar, 'maxLength') ?? 90,
	};
}

/** Rewrite extension formulas through the same product formula engine as the base rule. */
export function rewriteConditionalExtension(
	rule: Extract<ConditionalRule, { type: 'dataBar' }>,
	rewrite: (formula: string) => string,
): void {
	if (!rule.extensionXml) return;
	const doc = parseXml(rule.extensionXml);
	let changed = false;
	for (const formula of descendants(doc.documentElement, 'f', NS.xm)) {
		const before = formula.textContent ?? '';
		const next = rewrite(before);
		if (before !== next) {
			formula.textContent = next;
			changed = true;
		}
	}
	if (changed) rule.extensionXml = buildXml(doc);
}

/** Regenerate linked extension ranges from their rule, retaining unknown bar settings. */
export function conditionalExtensionsXml(sheet: Worksheet): string {
	const preserved = sheet.preserved.get('extLst') ?? [];
	const doc = parseXml(preserved[0] || `<extLst xmlns="${NS.x}"/>`);
	for (const xml of preserved.slice(1))
		for (const node of elements(parseXml(xml).documentElement))
			doc.documentElement.appendChild(doc.importNode(node, true));
	let ext = elements(doc.documentElement).find((e) => e.getAttribute('uri') === URI);
	let collection = first(ext, 'conditionalFormattings', NS.x14);
	for (const format of sheet.conditionalFormats)
		for (const rule of format.rules) {
			const icons = rule.type === 'iconSet' && isX14IconSet(rule.iconSet) && iconRuleXml(rule);
			const bar =
				rule.type === 'dataBar' && rule.extensionXml && rule.extensionId ? rule : undefined;
			const xml = icons || bar?.extensionXml;
			if (!xml || !format.ranges.length) continue;
			if (!ext) {
				ext = doc.createElementNS(NS.x, 'ext');
				ext.setAttribute('uri', URI);
				doc.documentElement.appendChild(ext);
			}
			if (!collection) {
				collection = doc.createElementNS(NS.x14, 'x14:conditionalFormattings');
				ext.appendChild(collection);
			}
			const group = doc.createElementNS(NS.x14, 'x14:conditionalFormatting');
			const node = doc.importNode(parseXml(xml).documentElement, true);
			if (bar) {
				writeSettings(node, bar);
				node.setAttribute('id', bar.extensionId!);
			}
			if (node.hasAttribute('priority')) node.setAttribute('priority', String(rule.priority));
			group.appendChild(node);
			const sqref = doc.createElementNS(NS.xm, 'xm:sqref');
			sqref.textContent = format.ranges.map(formatRange).join(' ');
			group.appendChild(sqref);
			collection.appendChild(group);
		}
	return elements(doc.documentElement).length ? inlineFragment(buildXml(doc)) : '';
}
