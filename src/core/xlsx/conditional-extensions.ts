import { NS, buildXml, children, elements, first, parseXml, type XmlElement } from '../xml/index';
import { areIconChoices, isIconSet, isX14IconRule } from './conditional-icons';
import type { CfvoThreshold, ConditionalFormat, ConditionalRule, Worksheet } from './model';
import { formatRange } from './address';
import { readExtendedConditionalFormula } from './read/conditional';
import { readFormulaText, writeFormulaText } from './read/formula-text';
import { parseSqref } from './read/sheet-props';
import { boolAttr, descendants, selfContainedXml, numAttr } from './read/xml-util';
import { el, escapeText, inlineFragment } from './write/xml-out';

const URI = '{78C0D931-6437-407d-A8EE-F0AAD7539E65}';

/** A rule of the extension that stays there as read: `read` is its priority there, `at` now. */
interface KeptRule {
	read: number;
	at: number;
	id: string;
}

const keptPriority = (sheet: Worksheet, read: number): number => sheet.keptRules?.[read] ?? read;

/** The `x14` rules that stay in the extension as read. */
export const keptRules = (sheet: Worksheet): KeptRule[] =>
	(sheet.preserved.get('extLst') ?? [])
		.filter((xml) => xml.includes('conditionalFormattings'))
		.flatMap((xml) => descendants(parseXml(xml).documentElement, 'cfRule', NS.x14))
		.map((rule) => {
			const read = numAttr(rule, 'priority') ?? 0;
			return { read, at: keptPriority(sheet, read), id: rule.getAttribute('id') ?? '' };
		})
		.filter(({ read }) => read > 0);

const keptNow = <T extends ConditionalRule>(sheet: Worksheet, rule: T): T => ({
	...rule,
	priority: keptPriority(sheet, rule.priority),
});

/** Gives the rules kept as read new priorities, when an edit renumbers those of the model. */
export function renumberKept(sheet: Worksheet, next: (at: number) => number): void {
	const kept = keptRules(sheet);
	if (kept.length)
		sheet.keptRules = Object.fromEntries(kept.map(({ read, at }) => [read, next(at)]));
}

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
				.filter((rule) => rule !== undefined)
				.map((rule) => keptNow(sheet, rule));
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

type IconRule = Extract<ConditionalRule, { type: 'iconSet' }>;

const ofPivot = (node: XmlElement): boolean =>
	boolAttr(node.parentNode as XmlElement | null, 'pivot') === true;

/** An icon rule of the extension, or undefined for one with content the model does not hold. */
function readIconRule(node: XmlElement): IconRule | undefined {
	const set = first(node, 'iconSet', NS.x14);
	const iconSet = set?.getAttribute('iconSet') ?? '3TrafficLights1';
	const priority = numAttr(node, 'priority') ?? 0;
	const formulas = children(node, 'f', NS.xm);
	if (
		!set ||
		!isIconSet(iconSet) ||
		priority <= 0 ||
		formulas.length > 1 ||
		elements(node).length > formulas.length + 1
	)
		return undefined;
	const cfvos = children(set, 'cfvo', NS.x14);
	const cfIcons = children(set, 'cfIcon', NS.x14);
	const custom = boolAttr(set, 'custom') === true;
	if (
		custom !== cfIcons.length > 0 ||
		cfvos.length !== Number(iconSet[0]) ||
		cfvos.length + cfIcons.length !== elements(set).length ||
		cfvos.some((cfvo) => elements(cfvo).some((child) => child.localName !== 'f'))
	)
		return undefined;
	const icons = cfIcons.map((icon) => {
		const name = icon.getAttribute('iconSet') ?? '';
		return name === 'NoIcons' ? null : { set: name, index: numAttr(icon, 'iconId') ?? -1 };
	});
	if (custom && !areIconChoices(icons, cfvos.length)) return undefined;
	const formula = formulas[0] && readFormulaText(formulas[0].textContent ?? '');
	return {
		type: 'iconSet',
		iconSet,
		priority,
		thresholds: cfvos.map((cfvo) => {
			const value = first(cfvo, 'f', NS.xm)?.textContent;
			return {
				type: (cfvo.getAttribute('type') ?? 'num') as CfvoThreshold['type'],
				...(value ? { value } : {}),
				...(boolAttr(cfvo, 'gte') === false ? { gte: false } : {}),
			};
		}),
		...(custom ? { icons } : {}),
		...(formula ? { formula } : {}),
		// Excel ignores it on icons of the user's own choice (MS-XLSX, CT_IconSet).
		...(!custom && boolAttr(set, 'reverse') ? { reverse: true } : {}),
		...(boolAttr(set, 'showValue') === false ? { showValue: false } : {}),
		...(boolAttr(node, 'stopIfTrue') ? { stopIfTrue: true } : {}),
	};
}

const NO_FORMATS: readonly ConditionalFormat[] = [];
const pivotFormats = new WeakMap<
	Worksheet,
	{
		xml: readonly string[];
		numbers: Worksheet['keptRules'];
		formats: readonly ConditionalFormat[];
	}
>();

/**
 * The icon rules of the sheet's PivotTables. They are drawn, but stay in the extension as read: the
 * report names each one by its priority, so editing them here would take them from their report.
 */
function pivotIconFormats(sheet: Worksheet): readonly ConditionalFormat[] {
	const xml = (sheet.preserved.get('extLst') ?? []).filter(
		(text) => text.includes('pivot=') && text.includes('iconSet'),
	);
	if (!xml.length) return NO_FORMATS;
	const known = pivotFormats.get(sheet);
	if (
		known?.xml.length === xml.length &&
		known.numbers === sheet.keptRules &&
		xml.every((text, i) => text === known.xml[i])
	)
		return known.formats;
	const formats: ConditionalFormat[] = [];
	for (const text of xml)
		for (const group of descendants(
			parseXml(text).documentElement,
			'conditionalFormatting',
			NS.x14,
		)) {
			if (!boolAttr(group, 'pivot')) continue;
			const ranges = parseSqref(first(group, 'sqref', NS.xm)?.textContent ?? undefined);
			const rules = children(group, 'cfRule', NS.x14)
				.flatMap((node) =>
					node.getAttribute('type') === 'iconSet' ? (readIconRule(node) ?? []) : [],
				)
				.map((rule) => keptNow(sheet, rule));
			if (ranges.length && rules.length) formats.push({ ranges, rules });
		}
	pivotFormats.set(sheet, { xml, numbers: sheet.keptRules, formats });
	return formats;
}

/** Every conditional format the sheet shows: those of the model and the icons of its PivotTables. */
export function shownConditionalFormats(sheet: Worksheet): readonly ConditionalFormat[] {
	const own = pivotIconFormats(sheet);
	return own.length ? [...sheet.conditionalFormats, ...own] : sheet.conditionalFormats;
}

const iconRuleXml = (rule: IconRule): string =>
	el(
		'x14:cfRule',
		{
			'xmlns:x14': NS.x14,
			'xmlns:xm': NS.xm,
			type: 'iconSet',
			priority: rule.priority,
			stopIfTrue: rule.stopIfTrue || undefined,
			activePresent: rule.formula === undefined ? undefined : true,
		},
		(rule.formula === undefined
			? ''
			: `<xm:f>${escapeText(writeFormulaText(rule.formula))}</xm:f>`) +
			el(
				'x14:iconSet',
				{
					iconSet: rule.iconSet,
					showValue: rule.showValue === false ? false : undefined,
					reverse: (!rule.icons && rule.reverse) || undefined,
					custom: rule.icons ? true : undefined,
				},
				rule.thresholds
					.map(({ type, value, gte }) =>
						el(
							'x14:cfvo',
							{ type, gte: gte === false ? false : undefined },
							value === undefined ? '' : `<xm:f>${escapeText(value)}</xm:f>`,
						),
					)
					.join('') +
					(rule.icons ?? [])
						.map((icon) =>
							el('x14:cfIcon', { iconSet: icon?.set ?? 'NoIcons', iconId: icon?.index ?? 0 }),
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
			const read = type === 'iconSet' && !ofPivot(node) ? readIconRule(node) : undefined;
			// A plain rule of an older set is here for a reason (a threshold on another sheet): it stays.
			const icons = read && isX14IconRule(read) ? read : undefined;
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

/**
 * Regenerate linked extension ranges from their rule, retaining unknown bar settings. `formats` are
 * the formats as written, and `kept` has the new priorities of the rules that stay as read.
 */
export function conditionalExtensionsXml(
	sheet: Worksheet,
	formats: readonly ConditionalFormat[],
	kept: ReadonlyMap<number, number>,
): string {
	const preserved = sheet.preserved.get('extLst') ?? [];
	const doc = parseXml(preserved[0] || `<extLst xmlns="${NS.x}"/>`);
	for (const xml of preserved.slice(1))
		for (const node of elements(parseXml(xml).documentElement))
			doc.documentElement.appendChild(doc.importNode(node, true));
	for (const rule of kept.size ? descendants(doc.documentElement, 'cfRule', NS.x14) : []) {
		const priority = kept.get(numAttr(rule, 'priority') ?? 0);
		if (priority !== undefined) rule.setAttribute('priority', String(priority));
	}
	let ext = elements(doc.documentElement).find((e) => e.getAttribute('uri') === URI);
	let collection = first(ext, 'conditionalFormattings', NS.x14);
	for (const format of formats)
		for (const rule of format.rules) {
			const icons = rule.type === 'iconSet' && isX14IconRule(rule) && iconRuleXml(rule);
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
			if (rule.pivot !== undefined) group.setAttribute('pivot', '1');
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
