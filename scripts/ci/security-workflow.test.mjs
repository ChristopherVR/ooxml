import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';

import { parse } from 'yaml';

const workflow = readFileSync(
	new URL('../../.github/workflows/security.yml', import.meta.url),
	'utf8',
);

test('security supersedes only running checks for the same pull request', () => {
	const concurrency = workflow.match(/^concurrency:\r?\n([\s\S]*?)(?=^\S)/mu)?.[1];
	assert.ok(concurrency);
	assert.match(
		concurrency,
		/^  group: security-\$\{\{ github\.event\.pull_request\.number \|\| github\.ref \}\}$/mu,
	);
	assert.match(
		concurrency,
		/^  cancel-in-progress: \$\{\{ github\.event_name == 'pull_request' \}\}$/mu,
	);
	assert.doesNotMatch(concurrency, /^\s*queue:\s*max\b/mu);
});

test('security jobs do not persist their write-scoped GitHub token in checkout', () => {
	const { jobs } = parse(workflow);
	for (const name of ['dependency-review', 'codeql']) {
		const checkouts = jobs[name].steps.filter(({ uses }) => uses?.startsWith('actions/checkout@'));
		assert.ok(checkouts.length > 0, name);
		for (const checkout of checkouts) {
			assert.equal(checkout.with?.['persist-credentials'], false, name);
		}
	}
});
const dependencyAudit = parse(
	readFileSync(new URL('../../.github/workflows/dependency-audit.yml', import.meta.url), 'utf8'),
);

test('dependency audit covers both committed lockfiles before and after merge', () => {
	for (const event of ['pull_request', 'push']) {
		assert.deepEqual(dependencyAudit.on[event]?.branches, ['main']);
		assert.deepEqual(dependencyAudit.on[event]?.paths, [
			'bun.lock',
			'desktop/bun.lock',
			'.github/workflows/dependency-audit.yml',
		]);
	}
	assert.ok(dependencyAudit.on.schedule.length > 0);
	assert.ok(Object.hasOwn(dependencyAudit.on, 'workflow_dispatch'));
	assert.deepEqual(dependencyAudit.jobs.audit.strategy.matrix.lockfile, [
		'bun.lock',
		'desktop/bun.lock',
	]);
});

test('dependency audit reads PR data without a writable or persisted checkout token', () => {
	assert.deepEqual(dependencyAudit.permissions, { contents: 'read' });
	assert.equal(dependencyAudit.jobs.audit.permissions, undefined);
	assert.equal(dependencyAudit.on.pull_request_target, undefined);
	const checkout = dependencyAudit.jobs.audit.steps.find(({ uses }) =>
		uses?.startsWith('actions/checkout@'),
	);
	assert.equal(checkout?.with['persist-credentials'], false);
});

test('comment scanner coverage checks run on changes without a writable token', () => {
	const workflow = parse(
		readFileSync(
			new URL('../../.github/workflows/comment-malware-tests.yml', import.meta.url),
			'utf8',
		),
	);
	for (const event of ['pull_request', 'push']) {
		assert.deepEqual(workflow.on[event].branches, ['main']);
		assert.ok(workflow.on[event].paths.includes('.github/security/**'));
		assert.ok(workflow.on[event].paths.includes('.github/workflows/comment-malware*.yml'));
	}
	assert.equal(workflow.on.pull_request_target, undefined);
	assert.deepEqual(workflow.permissions, { contents: 'read' });
	const { tests } = workflow.jobs;
	assert.equal(tests.permissions, undefined);
	const checkout = tests.steps.find(({ uses }) => uses?.startsWith('actions/checkout@'));
	assert.equal(checkout?.with['persist-credentials'], false);
	const testStep = tests.steps.find(({ run }) => run?.includes('-m unittest'));
	assert.match(testStep?.run ?? '', /^python3 -I -B -m unittest discover -s \.github\/security /u);
	assert.equal(testStep.env, undefined);
});

test('PR hygiene checks out only its trusted event commit and does not persist credentials', () => {
	const workflow = parse(
		readFileSync(new URL('../../.github/workflows/pr-hygiene.yml', import.meta.url), 'utf8'),
	);
	// github.sha is the trusted base-repository commit for this event, not the pull request head.
	assert.deepEqual(Object.keys(workflow.on), ['pull_request_target']);
	assert.deepEqual(workflow.permissions, { contents: 'read', 'pull-requests': 'read' });
	assert.equal(workflow.jobs.commits.permissions, undefined);
	assert.deepEqual(workflow.jobs.label.permissions, {
		contents: 'read',
		'pull-requests': 'write',
		issues: 'write',
	});
	for (const [name, job] of Object.entries(workflow.jobs)) {
		const checkouts = job.steps.filter(({ uses }) => uses?.startsWith('actions/checkout@'));
		assert.equal(checkouts.length, 1, name);
		assert.deepEqual(
			checkouts[0].with,
			{ ref: '${{ github.sha }}', 'persist-credentials': false },
			name,
		);
	}
});

test('Pages keeps checkout credentials out of the build and deploys with separate permissions', () => {
	const pages = parse(
		readFileSync(new URL('../../.github/workflows/pages.yml', import.meta.url), 'utf8'),
	);
	assert.deepEqual(pages.permissions, { contents: 'read' });
	const { build, deploy } = pages.jobs;
	assert.equal(build.permissions, undefined);
	const checkouts = build.steps.filter(({ uses }) => uses?.startsWith('actions/checkout@'));
	assert.equal(checkouts.length, 1);
	assert.equal(checkouts[0].with['fetch-depth'], 0);
	assert.equal(checkouts[0].with['persist-credentials'], false);
	assert.equal(deploy.needs, 'build');
	assert.deepEqual(deploy.permissions, { pages: 'write', 'id-token': 'write' });
	assert.equal(deploy.steps.length, 1);
	assert.match(deploy.steps[0].uses, /^actions\/deploy-pages@[a-f0-9]{40}$/u);
});
