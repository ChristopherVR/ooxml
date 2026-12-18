import { escapeText } from '../xml/lite-node';
import type { VisioPackage } from './package';
import { related, visioXml } from './parts';
import { attribute, child, children, yes, type Report, VISIO_NS } from './sheet';

/**
 * The validation part ([MS-VSDX] Validation: ValidationProperties, RuleSets and Issues) that
 * Visio's Check Diagram keeps in a drawing: its rule sets with their rules, the issues the last
 * check found and which of them the user ignored. The rule formulas (RuleFilter, RuleTest) are
 * ShapeSheet expressions; they are kept as text here, and `validation-check.ts` runs them.
 */
export const VISIO_VALIDATION_CONTENT_TYPE = 'application/vnd.ms-visio.validation+xml';
export const VISIO_VALIDATION_RELATIONSHIP =
	'http://schemas.microsoft.com/visio/2010/relationships/validation';
/** Bounds on what one validation part may hold before it is reported and left out of the model. */
export const VISIO_VALIDATION_LIMITS = {
	ruleSets: 1000,
	rules: 20_000,
	issues: 50_000,
	text: 65_536,
} as const;

/** Attributes the model does not name, kept so a rewrite loses nothing (unprefixed names only). */
export type VisioValidationOther = Readonly<Record<string, string>>;
export interface VisioValidationRule {
	id: string;
	nameU?: string;
	category?: string;
	description?: string;
	/** RuleTarget: 0 shape (the default), 1 page, 2 document. */
	target?: number;
	/** RuleFilter and RuleTest formula text; `''` for an empty element, absent for none. */
	filter?: string;
	test?: string;
	/** Ignored: the user ignored the rule, so a check leaves it and its saved issues alone. */
	ignored?: boolean;
	other?: VisioValidationOther;
}
export interface VisioValidationRuleSet {
	id: string;
	nameU?: string;
	name?: string;
	description?: string;
	/** Enabled; absent means Visio's default (enabled). */
	enabled?: boolean;
	/** RuleSetFlags: present when the element is, with its Hidden flag when saved. */
	flags?: { hidden?: boolean };
	rules: VisioValidationRule[];
	other?: VisioValidationOther;
}
export interface VisioValidationIssue {
	id: string;
	ignored?: boolean;
	/** IssueTarget: absent for a document issue; a page issue has no shape. */
	target?: { pageId?: string; shapeId?: string };
	/** RuleInfo: the rule set and rule that raised the issue. */
	rule?: { ruleSetId?: string; ruleId?: string };
	other?: VisioValidationOther;
}
export interface VisioValidation {
	/** ValidationProperties; LastValidated is the saved xsd:dateTime text, unchanged. */
	properties?: { lastValidated?: string; showIgnored?: boolean; other?: VisioValidationOther };
	/** RuleSets and Issues are absent when the part has no such element. */
	ruleSets?: VisioValidationRuleSet[];
	issues?: VisioValidationIssue[];
}

const id = (value: string | undefined) =>
	value !== undefined && /^\d{1,10}$/.test(value) ? value : undefined;
const bool = (value: string | undefined) => (value === undefined ? undefined : yes(value));

function bounded(value: string | undefined): string | undefined {
	if (value === undefined) return undefined;
	if (value.length > VISIO_VALIDATION_LIMITS.text) throw new RangeError('validation text');
	return value;
}

function other(node: Element, known: readonly string[]): { other?: VisioValidationOther } {
	const extra: Record<string, string> = {};
	for (const attr of Array.from(node.attributes)) {
		if (attr.name.includes(':') || attr.name === 'xmlns' || known.includes(attr.name)) continue;
		extra[attr.name] = bounded(attr.value)!;
	}
	return Object.keys(extra).length ? { other: extra } : {};
}

/** Adds each optional field only when it is defined (exact optional properties). */
function defined<T extends object>(fields: T): { [K in keyof T]: Exclude<T[K], undefined> } {
	return Object.fromEntries(Object.entries(fields).filter(([, value]) => value !== undefined)) as {
		[K in keyof T]: Exclude<T[K], undefined>;
	};
}

function formula(node: Element | undefined): string | undefined {
	return node ? bounded(node.textContent ?? '') : undefined;
}

/** Reads a parsed Validation root. Throws `RangeError` when a bound is exceeded. */
export function visioValidationFromXml(root: Element): VisioValidation {
	let rules = 0;
	const result: VisioValidation = {};
	const propertiesNode = child(root, 'ValidationProperties');
	if (propertiesNode)
		result.properties = {
			...defined({
				lastValidated: bounded(attribute(propertiesNode, 'LastValidated')),
				showIgnored: bool(attribute(propertiesNode, 'ShowIgnored')),
			}),
			...other(propertiesNode, ['LastValidated', 'ShowIgnored']),
		};
	const setsNode = child(root, 'RuleSets');
	if (setsNode) {
		const sets = children(setsNode, 'RuleSet');
		if (sets.length > VISIO_VALIDATION_LIMITS.ruleSets) throw new RangeError('rule sets');
		result.ruleSets = [];
		for (const set of sets) {
			const setId = id(attribute(set, 'ID'));
			if (setId === undefined) continue;
			const flagsNode = child(set, 'RuleSetFlags');
			const ruleNodes = children(set, 'Rule');
			rules += ruleNodes.length;
			if (rules > VISIO_VALIDATION_LIMITS.rules) throw new RangeError('rules');
			result.ruleSets.push({
				id: setId,
				...defined({
					nameU: bounded(attribute(set, 'NameU')),
					name: bounded(attribute(set, 'Name')),
					description: bounded(attribute(set, 'Description')),
					enabled: bool(attribute(set, 'Enabled')),
					flags: flagsNode ? defined({ hidden: bool(attribute(flagsNode, 'Hidden')) }) : undefined,
				}),
				rules: ruleNodes.flatMap((rule): VisioValidationRule[] => {
					const ruleId = id(attribute(rule, 'ID'));
					if (ruleId === undefined) return [];
					const target = attribute(rule, 'RuleTarget');
					return [
						{
							id: ruleId,
							...defined({
								nameU: bounded(attribute(rule, 'NameU')),
								category: bounded(attribute(rule, 'Category')),
								description: bounded(attribute(rule, 'Description')),
								target:
									target !== undefined && /^-?\d{1,5}$/.test(target) ? Number(target) : undefined,
								filter: formula(child(rule, 'RuleFilter')),
								test: formula(child(rule, 'RuleTest')),
								ignored: bool(attribute(rule, 'Ignored')),
							}),
							...other(rule, ['ID', 'NameU', 'Category', 'Description', 'RuleTarget', 'Ignored']),
						},
					];
				}),
				...other(set, ['ID', 'NameU', 'Name', 'Description', 'Enabled']),
			});
		}
	}
	const issuesNode = child(root, 'Issues');
	if (issuesNode) {
		const issues = children(issuesNode, 'Issue');
		if (issues.length > VISIO_VALIDATION_LIMITS.issues) throw new RangeError('issues');
		result.issues = issues.flatMap((issue): VisioValidationIssue[] => {
			const issueId = id(attribute(issue, 'ID'));
			if (issueId === undefined) return [];
			const target = child(issue, 'IssueTarget'),
				rule = child(issue, 'RuleInfo');
			return [
				{
					id: issueId,
					...defined({
						ignored: bool(attribute(issue, 'Ignored')),
						target: target
							? defined({
									pageId: id(attribute(target, 'PageID')),
									shapeId: id(attribute(target, 'ShapeID')),
								})
							: undefined,
						rule: rule
							? defined({
									ruleSetId: id(attribute(rule, 'RuleSetID')),
									ruleId: id(attribute(rule, 'RuleID')),
								})
							: undefined,
					}),
					...other(issue, ['ID', 'Ignored']),
				},
			];
		});
	}
	return result;
}

/** The drawing's validation part, or `undefined` when it has none or it cannot be read. */
export async function readVisioValidation(
	pkg: VisioPackage,
	documentPart: string,
	report: Report,
): Promise<VisioValidation | undefined> {
	const path = await related(pkg, documentPart, 'validation', false);
	if (!path) return undefined;
	try {
		return visioValidationFromXml(await visioXml(pkg, path, 'Validation'));
	} catch (error) {
		if (!(error instanceof RangeError)) throw error;
		report(
			'validation-limit',
			'The Check Diagram rule sets and issues exceed the safe bounds; they are kept unchanged and not listed.',
		);
		return undefined;
	}
}

/** Single-quoted attribute text, escaped as Visio writes it (a double quote stays literal). */
const quoted = (value: string) =>
	value.replace(
		/[&<>'\r\n\t]/g,
		(c) =>
			({ '&': '&amp;', '<': '&lt;', '>': '&gt;', "'": '&apos;' })[c] ?? `&#${c.charCodeAt(0)};`,
	);
const attrs = (fields: readonly (readonly [string, string | number | boolean | undefined])[]) =>
	fields
		.filter(([, value]) => value !== undefined)
		.map(
			([name, value]) =>
				` ${name}='${typeof value === 'boolean' ? (value ? '1' : '0') : quoted(String(value))}'`,
		)
		.join('');
const extra = (other: VisioValidationOther | undefined) =>
	attrs(Object.entries(other ?? {}).filter(([name]) => /^[A-Za-z_][\w.-]*$/.test(name)));
const element = (name: string, text: string | undefined) =>
	text === undefined ? '' : text ? `<${name}>${escapeText(text)}</${name}>` : `<${name}/>`;

/** Serializes a validation model as the part Visio writes (`visio/validation.xml`). */
export function writeVisioValidation(validation: VisioValidation): string {
	let xml = `<?xml version='1.0' encoding='utf-8' ?>\r\n<Validation xmlns='${VISIO_NS}' xmlns:r='http://schemas.openxmlformats.org/officeDocument/2006/relationships' xml:space='preserve'>`;
	const properties = validation.properties;
	if (properties)
		xml += `<ValidationProperties${attrs([
			['LastValidated', properties.lastValidated],
			['ShowIgnored', properties.showIgnored],
		])}${extra(properties.other)}/>`;
	if (validation.ruleSets) {
		xml += '<RuleSets>';
		for (const set of validation.ruleSets) {
			xml += `<RuleSet${attrs([
				['ID', set.id],
				['Name', set.name],
				['NameU', set.nameU],
				['Description', set.description],
				['Enabled', set.enabled],
			])}${extra(set.other)}>`;
			if (set.flags) xml += `<RuleSetFlags${attrs([['Hidden', set.flags.hidden]])}/>`;
			for (const rule of set.rules)
				xml += `<Rule${attrs([
					['ID', rule.id],
					['NameU', rule.nameU],
					['Category', rule.category],
					['Description', rule.description],
					['RuleTarget', rule.target],
					['Ignored', rule.ignored],
				])}${extra(rule.other)}>${element('RuleFilter', rule.filter)}${element('RuleTest', rule.test)}</Rule>`;
			xml += '</RuleSet>';
		}
		xml += '</RuleSets>';
	}
	if (validation.issues) {
		xml += validation.issues.length ? '<Issues>' : '<Issues/>';
		for (const issue of validation.issues) {
			xml += `<Issue${attrs([
				['ID', issue.id],
				['Ignored', issue.ignored],
			])}${extra(issue.other)}>`;
			if (issue.target)
				xml += `<IssueTarget${attrs([
					['PageID', issue.target.pageId],
					['ShapeID', issue.target.shapeId],
				])}/>`;
			if (issue.rule)
				xml += `<RuleInfo${attrs([
					['RuleSetID', issue.rule.ruleSetId],
					['RuleID', issue.rule.ruleId],
				])}/>`;
			xml += '</Issue>';
		}
		if (validation.issues.length) xml += '</Issues>';
	}
	return `${xml}</Validation>`;
}
