import type { EditVsdxResult } from './edit';
import { openRelatedPart, writeRelatedPart, type RelatedPartEdit } from './edit-related-part';
import type { VisioRecordValidationEdit, VisioValidationEdit } from './edit-validation-commands';
import { importRuleSets, readRuleSets } from './edit-validation-import';
import {
	appendValidation,
	VALIDATION,
	validationModel,
	validationSection,
} from './edit-validation-part';
import { fail } from './package-common';
import { visioXml } from './parts';
import { attribute, child, children } from './sheet';
import { mergeVisioRuleResults } from './validation-issues';

/** Which pages and shapes a drawing has, read page by page as issues name them. */
function targetReader(
	{ pkg, check }: RelatedPartEdit,
	pages: ReadonlyMap<string, string>,
	issues: readonly { pageId: string }[],
) {
	const shapes = new Map<string, Set<string>>();
	return {
		async load() {
			for (const { pageId } of issues) {
				const path = pages.get(pageId);
				if (!path || shapes.has(pageId)) continue;
				check();
				const root = await visioXml(pkg, path, 'PageContents');
				shapes.set(
					pageId,
					new Set(
						Array.from(
							root.getElementsByTagNameNS(root.namespaceURI, 'Shape'),
							(shape) => attribute(shape, 'ID') ?? '',
						),
					),
				);
			}
		},
		exists: ({ pageId, shapeId }: { pageId?: string; shapeId?: string }) =>
			pageId === undefined ||
			(pages.has(pageId) && (shapeId === undefined || !!shapes.get(pageId)?.has(shapeId))),
	};
}

async function record(
	context: RelatedPartEdit,
	pages: ReadonlyMap<string, string>,
	root: Element,
	edit: VisioRecordValidationEdit,
): Promise<boolean> {
	const validation = validationModel(root);
	const known = new Set(
		validation.ruleSets?.flatMap((set) => set.rules.map((rule) => `${set.id}/${rule.id}`)),
	);
	if (!edit.rules.every((rule) => known.has(`${rule.ruleSetId}/${rule.ruleId}`)))
		fail('EDIT_TARGET_NOT_FOUND', 'The checked rule does not exist.');
	const found = edit.rules.flatMap((rule) => rule.issues);
	const named = [...found, ...(validation.issues ?? []).map((issue) => issue.target ?? {})];
	const targets = targetReader(
		context,
		pages,
		named.flatMap(({ pageId }) => (pageId === undefined ? [] : [{ pageId }])),
	);
	await targets.load();
	if (!found.every(targets.exists))
		fail('EDIT_TARGET_NOT_FOUND', 'An issue names a page or shape that does not exist.');
	const saved = validation.issues ?? [];
	const merged = mergeVisioRuleResults(validation, edit.rules, targets.exists);
	if (merged === saved) return false;
	const issues = validationSection(root, 'Issues');
	const keep = new Set(merged);
	// The model holds the issues in order, without those whose ID cannot be read (they stay).
	let index = 0;
	for (const node of children(issues, 'Issue')) {
		if (!/^\d{1,10}$/.test(attribute(node, 'ID') ?? '')) continue;
		if (!keep.has(saved[index++]!)) issues.removeChild(node);
	}
	const before = new Set(saved);
	appendValidation(issues, 'Issues', { issues: merged.filter((issue) => !before.has(issue)) });
	if (edit.validated)
		validationSection(root, 'ValidationProperties').setAttribute('LastValidated', edit.validated);
	return true;
}

/** Sets a flag, leaving the attribute out at its default as Visio does. */
function setFlag(node: Element | undefined, name: string, value: boolean, normal: boolean) {
	if (!node) return fail('EDIT_TARGET_NOT_FOUND', 'The issue, rule or rule set does not exist.');
	const current = attribute(node, name);
	if ((current === undefined ? normal : /^(?:1|true)$/.test(current)) === value) return false;
	if (value === normal) node.removeAttribute(name);
	else node.setAttribute(name, value ? '1' : '0');
	return true;
}
const byId = (parent: Element | undefined, name: string, id: string) =>
	parent && children(parent, name).find((node) => attribute(node, 'ID') === id);

/** Check Diagram's results, ignored issues and rules, and rule sets, in the validation part. */
export async function editVsdxValidation(
	original: Uint8Array,
	context: RelatedPartEdit,
	pages: ReadonlyMap<string, string>,
	edits: readonly VisioValidationEdit[],
): Promise<EditVsdxResult> {
	const part = await openRelatedPart(context, VALIDATION);
	const { root } = part;
	let changed = false;
	for (const edit of edits) {
		context.check();
		if (edit.type === 'record-validation')
			changed = (await record(context, pages, root, edit)) || changed;
		else if (edit.type === 'import-rule-sets')
			changed = importRuleSets(root, await readRuleSets(edit.source, context)) || changed;
		else if (edit.type === 'enable-rule-set') {
			const set = byId(child(root, 'RuleSets'), 'RuleSet', edit.ruleSetId);
			changed = setFlag(set, 'Enabled', edit.enabled, true) || changed;
		} else {
			const { target } = edit;
			const node =
				'issueId' in target
					? byId(child(root, 'Issues'), 'Issue', target.issueId)
					: byId(byId(child(root, 'RuleSets'), 'RuleSet', target.ruleSetId), 'Rule', target.ruleId);
			changed = setFlag(node, 'Ignored', edit.ignored, false) || changed;
		}
	}
	if (!changed) return { bytes: original, changedParts: [], diagnostics: [] };
	// What is saved must be readable again.
	validationModel(root);
	return writeRelatedPart(context, VALIDATION, part, []);
}
