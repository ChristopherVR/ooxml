import type { RelatedPartEdit } from './edit-related-part';
import {
	appendValidation,
	ruleSetOf,
	validationModel,
	validationSection,
} from './edit-validation-part';
import { VisioPackage } from './package';
import { fail } from './package-common';
import { related, visioXml } from './parts';
import { attribute, child, children } from './sheet';
import type { VisioValidationRuleSet } from './validation';

const nameOf = (set: { nameU?: string; name?: string }) => (set.nameU ?? set.name)?.toLowerCase();

/** The rule sets of another drawing, as Visio copies them: without its issues and ignored marks. */
export async function readRuleSets(
	source: Uint8Array,
	{ limits }: RelatedPartEdit,
): Promise<VisioValidationRuleSet[]> {
	const pkg = await VisioPackage.openReadOnly(source, limits);
	const documentPart = await related(pkg, '', 'document');
	const path = documentPart && (await related(pkg, documentPart, 'validation', false));
	const sets = path ? validationModel(await visioXml(pkg, path, 'Validation')).ruleSets : undefined;
	if (!sets?.length) return fail('VALIDATION_NO_RULES', 'The drawing has no rule sets to import.');
	return sets.map((set) => ({
		...set,
		rules: set.rules.map((rule) => {
			const copy = { ...rule };
			delete copy.ignored;
			return copy;
		}),
	}));
}

export function importRuleSets(
	root: Element,
	imported: readonly VisioValidationRuleSet[],
): boolean {
	const sets = validationSection(root, 'RuleSets');
	const issues = child(root, 'Issues');
	const own = children(sets, 'RuleSet');
	const issueNodes = issues ? children(issues, 'Issue') : [];
	// An issue may name a rule set that is gone: a copy must not take its number over.
	let last = 0;
	for (const id of [...own.map((set) => attribute(set, 'ID')), ...issueNodes.map(ruleSetOf)])
		if (id && /^\d{1,10}$/.test(id) && id !== '4294967295') last = Math.max(last, Number(id));
	if (last + imported.length >= 0xffffffff)
		fail('LIMIT_VALIDATION', 'No rule set IDs remain available.');
	// The last of several copies with one name stays, as after one AddCopy each.
	const named = new Map<string, VisioValidationRuleSet>();
	for (const set of imported) if (nameOf(set)) named.set(nameOf(set)!, set);
	const copies = imported.filter((set) => !nameOf(set) || named.get(nameOf(set)!) === set);
	const replaced = new Set<string | undefined>();
	for (const set of own) {
		const nameU = attribute(set, 'NameU');
		const name = attribute(set, 'Name');
		const own = nameOf({
			...(nameU === undefined ? {} : { nameU }),
			...(name === undefined ? {} : { name }),
		});
		if (!own || !named.has(own)) continue;
		replaced.add(attribute(set, 'ID'));
		sets.removeChild(set);
	}
	for (const issue of issueNodes) {
		const id = ruleSetOf(issue);
		if (id !== undefined && replaced.has(id)) issues!.removeChild(issue);
	}
	appendValidation(sets, 'RuleSets', {
		ruleSets: copies.map((set) => ({ ...set, id: String(++last) })),
	});
	return true;
}
