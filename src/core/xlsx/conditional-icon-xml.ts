// The icon rules of the `x14` extension of a sheet, between its markup and the rule model.
import { NS, children, elements, first, type XmlElement } from '../xml/index';
import { areIconChoices, isIconSet, isRuleId, isSheetIconRule } from './conditional-icons';
import type { CfvoThreshold, ConditionalRule } from './model';
import { CFVO_TYPES } from './read/conditional';
import { readFormulaText, writeFormulaText } from './read/formula-text';
import { boolAttr, numAttr } from './read/xml-util';
import { el, escapeText } from './write/xml-out';

type IconRule = Extract<ConditionalRule, { type: 'iconSet' }>;

/** Whether a node has no attributes but these, apart from namespaces, and at most `count` elements. */
const hasOnly = (node: XmlElement, names: string, count: number): boolean =>
	elements(node).length <= count &&
	Array.from(node.attributes).every(
		({ name }) => /^xmlns(?::|$)/.test(name) || names.split(' ').includes(name),
	);

/** Whether rules are not those of a PivotTable, and have nothing beside them but their area. */
export const isPlainGroup = (group: XmlElement): boolean =>
	boolAttr(group, 'pivot') !== true &&
	hasOnly(group, 'pivot', Infinity) &&
	elements(group).every(({ localName }) => localName === 'cfRule' || localName === 'sqref');

/**
 * Whether the model holds all that is in an icon rule `readIconRule` can read. One with something
 * else is drawn, but has to stay as read, since a save would leave that out.
 */
export function isWholeIconRule(node: XmlElement): boolean {
	const set = first(node, 'iconSet', NS.x14)!;
	const id = node.getAttribute('id');
	return (
		(!id || isRuleId(id)) &&
		hasOnly(node, 'type priority id stopIfTrue activePresent', 2) &&
		hasOnly(set, 'iconSet showValue percent reverse custom', 10) &&
		boolAttr(set, 'percent') !== false &&
		children(set, 'cfIcon', NS.x14).every((icon) => hasOnly(icon, 'iconSet iconId', 0)) &&
		children(set, 'cfvo', NS.x14).every(
			(cfvo) => hasOnly(cfvo, 'type gte', 1) && CFVO_TYPES.has(cfvo.getAttribute('type') ?? 'num'),
		)
	);
}

/** An icon rule of the extension of `sheet`, or undefined for one that cannot be drawn. */
export function readIconRule(node: XmlElement, sheet: string): IconRule | undefined {
	const set = first(node, 'iconSet', NS.x14);
	const iconSet = set?.getAttribute('iconSet') ?? '3TrafficLights1';
	const priority = numAttr(node, 'priority') ?? 0;
	const formulas = children(node, 'f', NS.xm);
	if (
		!set ||
		!isIconSet(iconSet) ||
		!Number.isInteger(priority) ||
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
	const rule: IconRule = {
		type: 'iconSet',
		iconSet,
		priority,
		thresholds: cfvos.map((cfvo) => {
			const value = first(cfvo, 'f', NS.xm)?.textContent;
			return {
				type: (cfvo.getAttribute('type') ?? 'num') as CfvoThreshold['type'],
				...(value ? { value: readFormulaText(value) } : {}),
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
	// Earlier releases keep such a rule as read and go by its id in a room (`numberRules`).
	const id = node.getAttribute('id');
	if (id && isRuleId(id) && isSheetIconRule(rule, sheet)) rule.extensionId = id;
	return rule;
}

/** The rule as the extension holds it. */
export const iconRuleXml = (rule: IconRule): string =>
	el(
		'x14:cfRule',
		{
			'xmlns:x14': NS.x14,
			'xmlns:xm': NS.xm,
			type: 'iconSet',
			priority: rule.priority,
			// A peer can have written anything there.
			id: rule.extensionId && isRuleId(rule.extensionId) ? rule.extensionId : undefined,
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
							value === undefined ? '' : `<xm:f>${escapeText(writeFormulaText(value))}</xm:f>`,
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
