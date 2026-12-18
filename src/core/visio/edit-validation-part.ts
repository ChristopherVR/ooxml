import { parseXml } from '../xml/index';
import type { RelatedPartKind } from './edit-related-part';
import { fail } from './package-common';
import { attribute, child, children } from './sheet';
import {
	VISIO_VALIDATION_CONTENT_TYPE,
	VISIO_VALIDATION_RELATIONSHIP,
	visioValidationFromXml,
	writeVisioValidation,
	type VisioValidationIssue,
	type VisioValidationRuleSet,
} from './validation';

export const VALIDATION: RelatedPartKind = {
	name: 'validation',
	root: 'Validation',
	empty: '<ValidationProperties/><RuleSets/><Issues/>',
	contentType: VISIO_VALIDATION_CONTENT_TYPE,
	relationship: VISIO_VALIDATION_RELATIONSHIP,
	label: 'rule sets',
};
const ORDER = ['ValidationProperties', 'RuleSets', 'Issues'] as const;

/** A child of the validation root, created in the order the schema gives. */
export function validationSection(root: Element, name: (typeof ORDER)[number]): Element {
	const existing = child(root, name);
	if (existing) return existing;
	const node = root.ownerDocument!.createElementNS(root.namespaceURI, name);
	const after = ORDER.slice(ORDER.indexOf(name) + 1);
	root.insertBefore(
		node,
		after.map((next) => child(root, next)).find((next) => next !== undefined) ?? null,
	);
	return node;
}

/** The model of a part, or a refusal when the part is larger than the model may be. */
export function validationModel(root: Element) {
	try {
		return visioValidationFromXml(root);
	} catch (error) {
		if (!(error instanceof RangeError)) throw error;
		return fail('LIMIT_VALIDATION', 'The rule sets and issues exceed the safe bounds.');
	}
}

/** Adds rule sets or issues the way Visio writes them; everything already there stays as it is. */
export function appendValidation(
	parent: Element,
	name: 'RuleSets' | 'Issues',
	items: { ruleSets: VisioValidationRuleSet[] } | { issues: VisioValidationIssue[] },
): void {
	const written = child(parseXml(writeVisioValidation(items)).documentElement, name)!;
	for (const node of children(written, name === 'Issues' ? 'Issue' : 'RuleSet'))
		parent.appendChild(parent.ownerDocument!.importNode(node, true));
}

/** The rule set an Issue element names. */
export const ruleSetOf = (issue: Element) => {
	const info = child(issue, 'RuleInfo');
	return info && attribute(info, 'RuleSetID');
};
