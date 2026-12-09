#!/usr/bin/env node
/**
 * workflow-security.mjs: the GitHub Actions shapes code scanning (CodeQL's `actions/*` queries) has
 * flagged here, checked before they are committed. oxlint does not read YAML, so this runs beside
 * the security lint (`bun run lint:security` calls it; see docs/project/security-lint.md).
 *
 * 1. `untrusted-checkout-cache` (actions/cache-poisoning/poisonable-step and direct-cache): a job
 *    that a privileged event starts (schedule, workflow_dispatch, workflow_run, pull_request_target,
 *    a push to the default branch, release, issue_comment, ...) checks out a computed ref (`ref:` or
 *    `repository:` holding an expression other than the triggering commit, or a `git checkout` of
 *    one in `run:`) and uses a cache, directly or through a local composite action. Such a job
 *    holds the default branch's cache scope, so the code it checks out could poison that cache.
 * 2. `cache-write-from-untrusted-trigger`: a job of a `pull_request_target` or `workflow_run`
 *    workflow that saves a cache (`actions/cache`, `actions/cache/save`, a setup action's `cache:`).
 * 3. `expression-injection` (actions/code-injection): an attacker-controlled `github.event` field
 *    or `github.head_ref` expanded inside `run:` or an `actions/github-script` script. Pass it
 *    through `env:` and quote the variable instead.
 * 4. `missing-permissions` (actions/missing-workflow-permissions): a job with neither its own nor
 *    the workflow's `permissions:` block.
 *
 *   node scripts/lint/workflow-security.mjs
 */

import { readFileSync, readdirSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import { parse } from 'yaml';

import { readLocalAction } from '../ci/workflow-lint.mjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '../..');
const DEFAULT_BRANCH = 'main';

// Events whose runs hold the default branch's cache scope or a privileged token. `push` counts
// only when it can run on the default branch (see `pushesDefaultBranch`).
const PRIVILEGED = new Set([
	'schedule',
	'workflow_dispatch',
	'workflow_run',
	'pull_request_target',
	'push',
	'release',
	'issue_comment',
	'issues',
	'repository_dispatch',
	'discussion',
	'discussion_comment',
	'pull_request_review',
	'pull_request_review_comment',
	'delete',
	'registry_package',
	'page_build',
]);
const UNTRUSTED_CACHE_WRITERS = new Set(['pull_request_target', 'workflow_run']);
// The commit or ref that triggered the run: what a checkout without `ref:` takes anyway.
const TRIGGERING = new Set([
	'github.sha',
	'github.ref',
	'github.ref_name',
	'github.repository',
	'github.event.repository.default_branch',
	'github.event.repository.full_name',
]);
// Fields of the event an outside contributor writes (CodeQL's untrusted `github` context).
const UNTRUSTED_FIELD =
	/\bgithub\.(?:head_ref|event\.(?:issue\.(?:title|body)|pull_request\.(?:title|body|head\.(?:ref|label|repo\.default_branch))|comment\.body|review\.body|review_comment\.body|discussion\.(?:title|body)|pages\b[^}]*\.page_name|commits\b[^}]*\.(?:message|author\.(?:email|name))|head_commit\.(?:message|author\.(?:email|name))|workflow_run\.(?:head_branch|display_title|head_commit\.(?:message|author\.(?:email|name)))|inputs\b[^}]*))\b/u;
const GIT_CHECKOUT = /\bgit\s+(?:checkout|switch|reset\s+--hard|worktree\s+add)\b/u;

/** The events of a workflow's `on:` as a map of event name to its filter (or null). */
export function triggers(workflow) {
	const on = workflow?.on ?? workflow?.true;
	if (typeof on === 'string') return new Map([[on, null]]);
	if (Array.isArray(on)) return new Map(on.map((event) => [event, null]));
	return new Map(Object.entries(on ?? {}));
}

/** Whether a `push` trigger can run on the default branch. */
export function pushesDefaultBranch(filter, branch = DEFAULT_BRANCH) {
	if (!filter || typeof filter !== 'object') return true;
	const { branches, tags } = filter;
	if (Array.isArray(branches))
		return branches.some((pattern) => pattern === branch || String(pattern).includes('*'));
	if (Array.isArray(filter['branches-ignore'])) return !filter['branches-ignore'].includes(branch);
	return !Array.isArray(tags);
}

/** The privileged events that start a workflow. */
export function privilegedEvents(workflow, branch = DEFAULT_BRANCH) {
	return [...triggers(workflow)]
		.filter(([event]) => PRIVILEGED.has(event))
		.filter(([event, filter]) => event !== 'push' || pushesDefaultBranch(filter, branch))
		.map(([event]) => event);
}

const expressions = (text) =>
	[...String(text ?? '').matchAll(/\$\{\{([^}]*)\}\}/gu)].map(([, body]) => body.trim());

/**
 * Whether an expression names the triggering commit or repository, or a repository variable
 * (`vars.*`, set by an administrator), directly or through an `env.NAME` holding only those.
 */
function trusted(body, env, seen = new Set()) {
	if (TRIGGERING.has(body) || /^vars\.\w+$/u.test(body)) return true;
	const name = /^env\.(\w+)$/u.exec(body)?.[1];
	if (!name || seen.has(name) || env[name] === undefined) return false;
	seen.add(name);
	return expressions(env[name]).every((inner) => trusted(inner, env, seen));
}

/** The computed ref a step checks out, or null when it takes the triggering commit. */
export function computedCheckout(step, env = {}) {
	const action = String(step.uses ?? '').split('@')[0];
	const scope = { ...env, ...step.env };
	const untrusted = (text) => expressions(text).find((body) => !trusted(body, scope));
	if (action === 'actions/checkout') {
		for (const input of ['ref', 'repository']) {
			const computed = untrusted(step.with?.[input]);
			if (computed !== undefined) return `${input}: \${{ ${computed} }}`;
		}
		return null;
	}
	if (typeof step.run !== 'string' || !GIT_CHECKOUT.test(step.run)) return null;
	const inline = untrusted(step.run);
	if (inline !== undefined) return `git checkout of \${{ ${inline} }}`;
	for (const [name, value] of Object.entries(scope)) {
		const computed = untrusted(value);
		if (computed !== undefined && new RegExp(`\\$\\{?${name}\\b`, 'u').test(step.run))
			return `git checkout of $${name} (\${{ ${computed} }})`;
	}
	return null;
}

const disabled = (value) => value === false || value === 'false' || value === '';

// A false cache input says nothing about other steps in the composite. Only omit
// steps whose entire condition is the setup action's explicit opt-in predicate.
function requiresCacheInput(step) {
	const condition = typeof step.if === 'string' ? step.if.trim() : '';
	const body =
		condition.startsWith('${{') && condition.endsWith('}}')
			? condition.slice(3, -2).trim()
			: condition;
	return /^inputs\.cache\s*==\s*'true'$/u.test(body);
}

/** How a step uses a cache: 'save' (can write one), 'restore', or null. */
export function cacheUse(step, root, readAction = readLocalAction, seen = new Set()) {
	const uses = String(step.uses ?? '');
	const action = uses.split('@')[0];
	if (action === 'actions/cache/restore') return 'restore';
	if (action === 'actions/cache' || action === 'actions/cache/save') return 'save';
	if (/^(?:actions\/setup-[\w-]+|oven-sh\/setup-bun)$/u.test(action)) {
		const cache = step.with?.cache;
		if (cache !== undefined && !disabled(cache)) return 'save';
		// setup-go caches unless told not to.
		return action === 'actions/setup-go' && cache === undefined ? 'save' : null;
	}
	if (uses.startsWith('./') && !seen.has(uses)) {
		const ancestry = new Set([...seen, uses]);
		const local = readAction(root, uses);
		const input = local?.inputs?.cache;
		const cache = step.with?.cache ?? input?.default;
		const skipGuardedSteps = input !== undefined && cache !== undefined && disabled(cache);
		const steps = local?.runs?.steps ?? [];
		const found = steps
			.filter((inner) => !skipGuardedSteps || !requiresCacheInput(inner))
			.map((inner) => cacheUse(inner, root, readAction, ancestry));
		return found.includes('save') ? 'save' : found.includes('restore') ? 'restore' : null;
	}
	return null;
}

/** The untrusted fields a run script or github-script expands in place. */
export function injectedFields(step) {
	const scripts = [step.run];
	if (String(step.uses ?? '').startsWith('actions/github-script@')) scripts.push(step.with?.script);
	return scripts
		.flatMap((script) => expressions(script))
		.filter((body) => UNTRUSTED_FIELD.test(body));
}

/** Findings for one parsed workflow. */
export function lintWorkflowSecurity(
	workflow,
	{ file, root = ROOT, readAction = readLocalAction },
) {
	const findings = [];
	const events = privilegedEvents(workflow);
	const writers = [...triggers(workflow).keys()].filter((event) =>
		UNTRUSTED_CACHE_WRITERS.has(event),
	);
	for (const [jobId, job] of Object.entries(workflow?.jobs ?? {})) {
		const where = `${file} job ${jobId}`;
		if (job.permissions === undefined && workflow.permissions === undefined)
			findings.push(
				`${where}: missing-permissions: give the job or the workflow a permissions block`,
			);
		const steps = job.steps ?? [];
		const env = { ...workflow.env, ...job.env };
		const checkout = steps.map((step) => computedCheckout(step, env)).find(Boolean);
		const caches = steps.map((step) => [step, cacheUse(step, root, readAction)]);
		const cached = caches.find(([, use]) => use);
		if (checkout && cached && events.length)
			findings.push(
				`${where}: untrusted-checkout-cache: checks out ${checkout} and uses a cache (${cached[0].uses}) ` +
					`on ${events.join(', ')}; check out the triggering commit, or drop the cache`,
			);
		const saved = caches.find(([, use]) => use === 'save');
		if (saved && writers.length)
			findings.push(
				`${where}: cache-write-from-untrusted-trigger: ${saved[0].uses} saves a cache on ${writers.join(', ')}; restore only (actions/cache/restore)`,
			);
		steps.forEach((step, index) => {
			for (const field of injectedFields(step))
				findings.push(
					`${where} step "${step.name ?? step.uses ?? index + 1}": expression-injection: \${{ ${field} }} is expanded into a script; pass it through env:`,
				);
		});
	}
	return findings;
}

/** Findings for one composite action: expression injection in its steps. */
export function lintActionSecurity(action, { file }) {
	return (action?.runs?.steps ?? []).flatMap((step, index) =>
		injectedFields(step).map(
			(field) =>
				`${file} step ${index + 1}: expression-injection: \${{ ${field} }} is expanded into a script; pass it through env:`,
		),
	);
}

/** Every finding in the workflows and composite actions of the repository at `root`. */
export function lintWorkflowsSecurity(root = ROOT) {
	const findings = [];
	const workflows = join(root, '.github/workflows');
	for (const name of readdirSync(workflows)
		.filter((entry) => /\.ya?ml$/u.test(entry))
		.sort()) {
		const file = `.github/workflows/${name}`;
		findings.push(
			...lintWorkflowSecurity(parse(readFileSync(join(workflows, name), 'utf8')), { file, root }),
		);
	}
	let actions = [];
	try {
		actions = readdirSync(join(root, '.github/actions')).sort();
	} catch {
		// no composite actions
	}
	for (const name of actions) {
		const action = readLocalAction(root, `./.github/actions/${name}`);
		if (action) findings.push(...lintActionSecurity(action, { file: `.github/actions/${name}` }));
	}
	return findings;
}

/** Runs the check, printing findings; returns the exit code. */
export function main({ github = false, root = ROOT } = {}) {
	const findings = lintWorkflowsSecurity(root);
	for (const finding of findings) console.error(github ? `::error::${finding}` : finding);
	if (findings.length) {
		console.error(
			`\nworkflow-security: ${findings.length} finding(s). Fix them; the rules mirror code scanning ` +
				'alerts (docs/project/security-lint.md).',
		);
		return 1;
	}
	console.log('workflow-security: no findings in the workflows and composite actions.');
	return 0;
}

if (process.argv[1] && fileURLToPath(import.meta.url) === resolve(process.argv[1]))
	process.exitCode = main({ github: process.argv.includes('--format=github') });
