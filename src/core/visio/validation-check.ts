import { parseVisioFormula, VisioFormulaError } from './formula';
import { withOperationMemory } from './memory-budget';
import { VisioPackage } from './package';
import type { VisioPackageLimits } from './package-common';
import { indexedPart, related, visioXml } from './parts';
import { attribute, child, children } from './sheet';
import {
	readVisioValidation,
	VISIO_VALIDATION_LIMITS,
	type VisioValidationRule,
} from './validation';
import { readRuleScope, type RuleScope, type RuleShape } from './validation-scope';
import { RuleBudget, RuleEvaluator, type RuleTarget } from './validation-evaluate';
import { parsingSteps, walkRule } from './validation-parse';
import { RuleUnproven, unproven, type VisioRuleSkipReason } from './validation-values';

/** Where a rule raised an issue: a shape, a page (no shape) or the document (neither). */
export interface VisioRuleTarget {
	pageId?: string;
	shapeId?: string;
}
export interface VisioRuleResult {
	ruleSetId: string;
	ruleId: string;
	/** An ignored rule is not run. A rule that was not checked is never reported as passed. */
	status: 'checked' | 'ignored' | 'not-checked';
	reason?: VisioRuleSkipReason;
	/** What could not be evaluated: a function, a cell or a construct, in English. */
	detail?: string;
	/** The targets that break the rule; empty unless `status` is `checked`. */
	issues: VisioRuleTarget[];
}
export interface VisioRuleCheckOptions {
	limits?: Partial<VisioPackageLimits>;
	/** Evaluation steps of all rules on all shapes together. */
	maxSteps?: number;
}

/**
 * Steps every rule of a check shares, about a second of work. One formula still has the 8,192
 * steps, 64 levels and 8,192 characters of any ShapeSheet formula.
 */
export const VISIO_RULE_CHECK_STEPS = 4_000_000;

/**
 * The lower-case cells that expressions name, also inside their FILTERSET filters. Reading stops
 * when the limit is spent: no rule is checked after that.
 */
function namedCells(sources: Iterable<string>, budget: RuleBudget): Set<string> {
	const cells = new Set<string>(),
		seen = new Set<string>();
	const pending = [...sources];
	for (let source = pending.pop(); source !== undefined; source = pending.pop()) {
		if (seen.has(source)) continue;
		seen.add(source);
		try {
			budget.spend(parsingSteps(source));
			walkRule(
				parseVisioFormula(source, { qualified: true }),
				({ cell }) => cells.add(cell.toLowerCase()),
				(filter) => pending.push(filter),
			);
		} catch (error) {
			if (error instanceof RuleUnproven) break;
			if (!(error instanceof VisioFormulaError)) throw error;
		}
	}
	return cells;
}

interface MasterNames {
	name: string | undefined;
	/** The only top-level shape, which an instance is. */
	root: string | undefined;
	/** Every shape of the master, and whether it has a name of its own. */
	shapes: Map<string, boolean>;
}
async function readMasterNames(
	input: Uint8Array | ArrayBuffer,
	limits: Partial<VisioPackageLimits>,
): Promise<Map<string, MasterNames>> {
	const pkg = await VisioPackage.openReadOnly(input, limits);
	const documentPart = (await related(pkg, '', 'document'))!;
	const part = await related(pkg, documentPart, 'masters', false);
	const result = new Map<string, MasterNames>();
	if (!part) return result;
	for (const master of children(await visioXml(pkg, part, 'Masters'), 'Master')) {
		const path = await indexedPart(pkg, part, master, 'master');
		const root = await visioXml(pkg, path, 'MasterContents');
		const top = children(child(root, 'Shapes'), 'Shape');
		result.set(attribute(master, 'ID') ?? '', {
			name: attribute(master, 'NameU'),
			root: top.length === 1 ? attribute(top[0], 'ID') : undefined,
			shapes: new Map(
				Array.from(root.getElementsByTagNameNS(root.namespaceURI, 'Shape'), (shape) => [
					attribute(shape, 'ID') ?? '',
					shape.hasAttribute('NameU'),
				]),
			),
		});
	}
	return result;
}

/** MASTERNAME(): the master and its shape, as `Dynamic connector:Sheet.5`. */
function masterName(shape: RuleShape, masters: ReadonlyMap<string, MasterNames>): string {
	const part = shape.attributes.get('MasterShape');
	let owner: RuleShape | undefined = shape;
	while (owner && !owner.attributes.has('Master')) owner = owner.parent;
	if (!owner) return part === undefined ? '<no master>' : unproven('MASTERNAME');
	const master = masters.get(owner.attributes.get('Master')!);
	const id = owner === shape ? (part === undefined ? master?.root : undefined) : part;
	return id !== undefined && master?.name && master.shapes.get(id) === false
		? `${master.name}:Sheet.${id}`
		: unproven('MASTERNAME');
}

/** One at a time: a rule that stops early, or meets a spent limit, costs no list of them all. */
function* targetsOf(scope: RuleScope, rule: VisioValidationRule): Generator<RuleTarget> {
	const target = rule.target ?? 0;
	if (target === 2) yield { kind: 'document' };
	else if (target !== 0 && target !== 1) unproven('RuleTarget');
	else
		for (const page of scope.pages)
			if (target === 1) yield { kind: 'page', page };
			else for (const shape of page.targets) yield { kind: 'shape', shape, page };
}

/** Both expressions are empty: an add-in checks the rule (its own code adds the issues). */
const byCode = (rule: VisioValidationRule) => !rule.filter?.trim() && !rule.test?.trim();

/** Reads what `sources` need of the drawing. Exported for the comparison with Visio. */
export async function createRuleEvaluator(
	input: Uint8Array | ArrayBuffer,
	sources: readonly string[],
	limits: Partial<VisioPackageLimits>,
	maxSteps = VISIO_RULE_CHECK_STEPS,
): Promise<RuleEvaluator> {
	const budget = new RuleBudget(maxSteps);
	const scope = await readRuleScope(input, namedCells(sources, budget), limits);
	const masters = sources.some((source) => /NAME/i.test(source))
		? await readMasterNames(input, limits)
		: new Map<string, MasterNames>();
	return new RuleEvaluator(scope, budget, (shape) => masterName(shape, masters));
}

function checkRule(
	evaluator: RuleEvaluator,
	rule: VisioValidationRule,
	room: number,
): VisioRuleTarget[] {
	const issues: VisioRuleTarget[] = [];
	for (const target of targetsOf(evaluator.scope, rule)) {
		evaluator.budget.spend(1);
		if (rule.filter?.trim() && !evaluator.condition(rule.filter, target)) continue;
		if (!rule.test?.trim() || evaluator.condition(rule.test, target)) continue;
		// A part only the master describes has no ID an issue could name.
		if (target.kind === 'shape' && !target.shape.saved) return unproven('a shape without an ID');
		if (issues.length >= room) throw new RuleUnproven('limit');
		issues.push({
			...(target.kind === 'document' ? {} : { pageId: target.page.id }),
			...(target.kind === 'shape' ? { shapeId: target.shape.id } : {}),
		});
	}
	return issues;
}

/**
 * Runs the enabled rule sets of a drawing as Visio's Check Diagram does: RuleFilter picks the
 * targets a rule applies to (an empty one picks all), and each of them where RuleTest is not true
 * is an issue. Every rule says whether it was checked; one that needs anything this evaluator
 * cannot prove, on any target, is `not-checked` and has no issues.
 * https://learn.microsoft.com/en-us/office/vba/api/visio.validationrule.filterexpression
 * https://learn.microsoft.com/en-us/office/vba/api/visio.validationrule.testexpression
 */
export async function checkVisioValidationRules(
	input: Uint8Array | ArrayBuffer,
	options: VisioRuleCheckOptions = {},
): Promise<VisioRuleResult[]> {
	const limits = withOperationMemory(options.limits, input.byteLength, 'open');
	const pkg = await VisioPackage.openReadOnly(input, limits);
	const documentPart = await related(pkg, '', 'document');
	const validation =
		documentPart && (await readVisioValidation(pkg, documentPart, () => undefined));
	const rules = (validation ? (validation.ruleSets ?? []) : [])
		.filter((set) => set.enabled !== false)
		.flatMap((set) => set.rules.map((rule) => ({ set, rule })));
	const runnable = rules.filter(({ rule }) => !rule.ignored && !byCode(rule));
	const sources = runnable.flatMap(({ rule }) => [rule.filter ?? '', rule.test ?? '']);
	const evaluator = runnable.length
		? await createRuleEvaluator(input, sources, limits, options.maxSteps)
		: undefined;
	// An issue names its rule by these two numbers.
	const key = (set: { id: string }, rule: { id: string }) => `${set.id}/${rule.id}`;
	const uses = new Map<string, number>();
	for (const { set, rule } of rules) uses.set(key(set, rule), (uses.get(key(set, rule)) ?? 0) + 1);
	let room: number = VISIO_VALIDATION_LIMITS.issues;
	return rules.map(({ set, rule }): VisioRuleResult => {
		const result = { ruleSetId: set.id, ruleId: rule.id, issues: [] };
		if (rule.ignored) return { ...result, status: 'ignored' };
		if (byCode(rule)) return { ...result, status: 'not-checked', reason: 'code' };
		try {
			if (uses.get(key(set, rule)) !== 1) return unproven('a repeated rule ID');
			const issues = checkRule(evaluator!, rule, room);
			room -= issues.length;
			return { ...result, status: 'checked', issues };
		} catch (error) {
			if (!(error instanceof RuleUnproven)) throw error;
			return {
				...result,
				status: 'not-checked',
				reason: error.reason,
				...(error.detail === undefined ? {} : { detail: error.detail }),
			};
		}
	});
}
