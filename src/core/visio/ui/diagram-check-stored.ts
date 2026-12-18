import type { VisioDocument, VisioShape } from '../model';
import { visioIssueTarget } from '../validation-issues';
import type { VisioDiagramIssue } from './diagram-check';

/** How an issue Visio stored in the drawing reads in the Issues window. */
export interface VisioStoredIssueInfo {
	/** The rule set's display name (Name, else NameU, else its ID). */
	ruleSetName: string;
	/** The rule's universal name, else its ID. */
	ruleName: string;
	/** Ignored, itself or with its whole rule. */
	ignored: boolean;
	/** The issue's ID in the drawing. */
	issueId?: string;
	/** The IDs of its rule, when the drawing still has that rule. */
	rule?: { ruleSetId: string; ruleId: string };
	/** True when the whole rule is ignored. */
	ruleIgnored?: boolean;
	/** True when the issue's rule set is hidden in Visio's rule set list. */
	hidden: boolean;
}

function findShape(shapes: readonly VisioShape[], id: string): VisioShape | undefined {
	for (const shape of shapes) {
		if (shape.id === id) return shape;
		const nested = findShape(shape.children, id);
		if (nested) return nested;
	}
	return undefined;
}

/**
 * The issues of the drawing's own rules (its validation part), as the Issues window lists them.
 * They are listed as the last check saved them; `checkVisioValidationRules` runs the rules again.
 */
export function storedVisioDiagramIssues(
	document: VisioDocument,
	limit = 5000,
): VisioDiagramIssue[] {
	const validation = document.validation;
	if (!validation?.issues?.length) return [];
	const sets = new Map(validation.ruleSets?.map((set) => [set.id, set]));
	const pages = new Map(document.pages.map((page) => [page.id, page]));
	const issues: VisioDiagramIssue[] = [];
	for (const issue of validation.issues) {
		if (issues.length >= limit) break;
		const set = issue.rule?.ruleSetId === undefined ? undefined : sets.get(issue.rule.ruleSetId);
		const rule = set?.rules.find((item) => item.id === issue.rule?.ruleId);
		const { pageId = '', shapeId = '' } = visioIssueTarget(issue);
		const page = pages.get(pageId);
		const shape = page && shapeId ? findShape(page.shapes, shapeId) : undefined;
		const shapeName = shape ? shape.name || `Shape ${shape.id}` : shapeId ? `Shape ${shapeId}` : '';
		const ruleName = rule?.nameU ?? (issue.rule?.ruleId ? `Rule ${issue.rule.ruleId}` : 'Rule');
		const subject = shapeName || (page ? page.name : pageId ? `Page ${pageId}` : 'Document');
		const stored: VisioStoredIssueInfo = {
			ruleSetName: set?.name ?? set?.nameU ?? (set ? `Rule set ${set.id}` : 'Saved Visio rule set'),
			ruleName,
			ignored: issue.ignored === true || rule?.ignored === true,
			hidden: set?.flags?.hidden === true,
			issueId: issue.id,
			...(set && rule
				? { rule: { ruleSetId: set.id, ruleId: rule.id }, ruleIgnored: rule.ignored === true }
				: {}),
		};
		issues.push({
			id: `stored:${issue.id}`,
			ruleId: 'stored',
			ruleSet: 'stored',
			pageId,
			shapeId,
			shapeName,
			message: `${subject}: ${rule?.description || ruleName}`,
			stored,
		});
	}
	return issues;
}
