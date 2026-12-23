import assert from 'node:assert/strict';
import { readFileSync, readdirSync } from 'node:fs';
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

test('sample generator edits run the language security scan on pull requests and main', () => {
	const { on } = parse(workflow);
	for (const event of ['pull_request', 'push']) {
		assert.ok(on[event].paths.includes('samples/generators/**'), event);
	}
	assert.deepEqual(on.push.branches, ['main']);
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

test('dependency audit covers committed npm and Rust lockfiles before and after merge', () => {
	for (const event of ['pull_request', 'push']) {
		assert.deepEqual(dependencyAudit.on[event]?.branches, ['main']);
		assert.deepEqual(dependencyAudit.on[event]?.paths, [
			'bun.lock',
			'desktop/bun.lock',
			'desktop/src-tauri/Cargo.lock',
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
	assert.equal(dependencyAudit.on.pull_request_target, undefined);
	for (const name of ['audit', 'audit-cargo']) {
		const { permissions, steps } = dependencyAudit.jobs[name];
		assert.equal(permissions, undefined, name);
		const checkout = steps.find(({ uses }) => uses?.startsWith('actions/checkout@'));
		assert.equal(checkout?.with['persist-credentials'], false, name);
	}
});

test('desktop Rust audit checks a committed snapshot from an isolated directory', () => {
	const { env, steps } = dependencyAudit.jobs['audit-cargo'];
	assert.match(env.CARGO_AUDIT_VERSION, /^\d+\.\d+\.\d+$/u);
	assert.match(env.CARGO_AUDIT_SHA256, /^[a-f0-9]{64}$/u);
	const { run } = steps.find(({ name }) => name === 'Check the desktop lockfile against RustSec');
	assert.match(
		run,
		/git show HEAD:desktop\/src-tauri\/Cargo\.lock > "\$audit_dir\/Cargo\.lock"\ncd "\$audit_dir"/u,
	);
	assert.match(
		run,
		/sha256sum --check --strict\ntar -xzf .*\n\.\/cargo-audit audit --file Cargo\.lock --db advisory-db\n$/u,
	);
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

test('no workflow starts on pull_request_target, which GitHub blocks in public repositories', () => {
	const folder = new URL('../../.github/workflows/', import.meta.url);
	for (const name of readdirSync(folder)) {
		const { on } = parse(readFileSync(new URL(name, folder), 'utf8'));
		assert.ok(![on].flat().includes('pull_request_target'), name);
		assert.equal(on.pull_request_target, undefined, name);
	}
});

test('PR hygiene judges a pull request by the checker of its base branch, with a read-only token', () => {
	const workflow = parse(
		readFileSync(new URL('../../.github/workflows/pr-hygiene.yml', import.meta.url), 'utf8'),
	);
	assert.deepEqual(Object.keys(workflow.on), ['pull_request']);
	assert.deepEqual(workflow.permissions, { contents: 'read', 'pull-requests': 'read' });
	assert.deepEqual(Object.keys(workflow.jobs), ['commits']);
	const { commits } = workflow.jobs;
	assert.equal(commits.permissions, undefined);
	const checkouts = commits.steps.filter(({ uses }) => uses?.startsWith('actions/checkout@'));
	assert.equal(checkouts.length, 1);
	assert.deepEqual(checkouts[0].with, {
		ref: '${{ github.base_ref }}',
		'persist-credentials': false,
	});
});

test('PR labels follow PR hygiene and take nothing of the pull request but its metadata', () => {
	const workflow = parse(
		readFileSync(new URL('../../.github/workflows/pr-labels.yml', import.meta.url), 'utf8'),
	);
	assert.deepEqual(workflow.on, {
		workflow_run: { workflows: ['PR hygiene'], types: ['completed'] },
	});
	assert.deepEqual(workflow.permissions, { contents: 'read' });
	const { label } = workflow.jobs;
	assert.match(label.if, /workflow_run\.event == 'pull_request'/u);
	assert.deepEqual(label.permissions, { contents: 'read', 'pull-requests': 'write' });
	const [checkout, find, ...rest] = label.steps;
	assert.match(checkout.uses, /^actions\/checkout@[a-f0-9]{40}$/u);
	assert.equal(checkout.with.ref, undefined);
	assert.equal(checkout.with['persist-credentials'], false);
	assert.equal(find.id, 'find');
	assert.equal(rest.length, 3);
	for (const step of rest) {
		assert.match(step.uses, /^actions\/(?:labeler|github-script)@[a-f0-9]{40}$/u);
		assert.equal(step.if, 'steps.find.outputs.number');
		assert.equal(
			step.env?.PR ?? step.with['pr-number'],
			'${{ steps.find.outputs.number }}',
			step.name,
		);
	}
	assert.ok(label.steps.every(({ run }) => run === undefined));
});

test('PR labels are provisioned by the separate catalog sync', () => {
	const catalog = JSON.parse(
		readFileSync(new URL('../../.github/labels.json', import.meta.url), 'utf8'),
	);
	const known = new Set(catalog.map(({ name }) => name));
	const paths = parse(readFileSync(new URL('../../.github/labeler.yml', import.meta.url), 'utf8'));
	for (const label of [
		...Object.keys(paths),
		'breaking',
		...['XS', 'S', 'M', 'L', 'XL'].map((size) => 'size: ' + size),
	]) {
		assert.ok(known.has(label), label + ' must be provisioned by the Labels workflow');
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

test('label synchronization uses its API token without persisting checkout credentials', () => {
	const labels = parse(
		readFileSync(new URL('../../.github/workflows/labels.yml', import.meta.url), 'utf8'),
	);
	assert.deepEqual(labels.permissions, { contents: 'read', issues: 'write' });
	assert.equal(labels.jobs.sync.permissions, undefined);
	const checkout = labels.jobs.sync.steps.find(({ uses }) => uses?.startsWith('actions/checkout@'));
	assert.equal(checkout?.with?.['persist-credentials'], false);
});

test('release separates repository writes, signing, npm publication and workflow dispatches', () => {
	const release = parse(
		readFileSync(new URL('../../.github/workflows/release.yml', import.meta.url), 'utf8'),
	);
	assert.deepEqual(release.permissions, { contents: 'read' });
	const writers = {};
	for (const [name, job] of Object.entries(release.jobs)) {
		const permissions = job.permissions ?? release.permissions;
		assert.equal(typeof permissions, 'object', name);
		if (Object.values(permissions).includes('write')) writers[name] = permissions;
		for (const step of job.steps ?? []) {
			if (step.uses?.startsWith('actions/checkout@')) {
				assert.equal(step.with?.['persist-credentials'], false, name);
			}
		}
	}
	assert.deepEqual(writers, {
		release: { contents: 'write' },
		publish: { contents: 'read', 'id-token': 'write' },
		'sign-release': { contents: 'read', 'id-token': 'write' },
		'attach-release-assets': { contents: 'write' },
		'refresh-release-pages': { actions: 'write' },
		'word-pdf-corpus': { actions: 'write' },
	});
	assert.equal(release.jobs.publish.environment, 'npm');
	assert.equal(release.jobs['sign-release'].environment, undefined);
	assert.ok(release.jobs['attach-release-assets'].needs.includes('sign-release'));
});

test('release retention confines authentication to gh and does not use package caches', () => {
	const retention = parse(
		readFileSync(new URL('../../.github/workflows/prune-releases.yml', import.meta.url), 'utf8'),
	);
	assert.deepEqual(retention.permissions, { contents: 'read' });
	const { prune } = retention.jobs;
	assert.deepEqual(prune.permissions, { contents: 'write' });
	assert.equal(retention.env?.GH_TOKEN, undefined);
	assert.equal(prune.env?.GH_TOKEN, undefined);
	const checkout = prune.steps.find(({ uses }) => uses?.startsWith('actions/checkout@'));
	assert.equal(checkout?.with?.['persist-credentials'], false);
	const node = prune.steps.find(({ uses }) => uses?.startsWith('actions/setup-node@'));
	assert.equal(node?.with?.['package-manager-cache'], false);
	assert.equal(node?.with?.cache, undefined);
	assert.deepEqual(
		prune.steps.filter(({ env }) => env?.GH_TOKEN).map(({ name }) => name),
		['Prune old releases'],
	);
});

test('CI artifact producers do not persist checkout credentials', () => {
	const ci = parse(
		readFileSync(new URL('../../.github/workflows/ci.yml', import.meta.url), 'utf8'),
	);
	const checkouts = Object.entries(ci.jobs).flatMap(([name, { steps = [] }]) =>
		steps.some(({ uses }) => uses?.startsWith('actions/upload-artifact@'))
			? steps
					.filter(({ uses }) => uses?.startsWith('actions/checkout@'))
					.map((step) => [name, step])
			: [],
	);
	assert.ok(checkouts.length > 0);
	for (const [name, checkout] of checkouts) {
		assert.equal(checkout.with?.['persist-credentials'], false, name);
	}
});

test('native Office checks the repository and main ref before requesting a self-hosted runner', () => {
	const acceptance = parse(
		readFileSync(new URL('../../.github/workflows/office-acceptance.yml', import.meta.url), 'utf8'),
	);
	assert.deepEqual(Object.keys(acceptance.on), ['schedule', 'workflow_dispatch']);
	assert.deepEqual(acceptance.permissions, { contents: 'read' });

	// Check the job condition, not a step condition: the runner is assigned before any step.
	const job = acceptance.jobs.acceptance;
	assert.ok(job['runs-on'].includes('self-hosted'));
	assert.equal(typeof job.if, 'string');
	const gates = /^github\.repository == '([^']+)' && github\.ref == '([^']+)'$/u.exec(job.if);
	assert.ok(gates, 'the job must require both the repository and branch ref');
	const [, repository, ref] = gates;
	const cases = [
		['weekly default branch', 'ChristopherVR/ooxml', 'refs/heads/main', true],
		['manual main branch', 'ChristopherVR/ooxml', 'refs/heads/main', true],
		['manual alternate branch', 'ChristopherVR/ooxml', 'refs/heads/topic', false],
		['tag named main', 'ChristopherVR/ooxml', 'refs/tags/main', false],
		['fork default branch', 'other/ooxml', 'refs/heads/main', false],
		['other repository default branch', 'ChristopherVR/another', 'refs/heads/main', false],
		['case-insensitive canonical name', 'christophervr/ooxml', 'refs/heads/main', true],
		['case-insensitive branch ref', 'ChristopherVR/ooxml', 'refs/heads/MAIN', true],
	];
	for (const [name, actualRepository, actualRef, expected] of cases) {
		// GitHub string comparisons are case-insensitive.
		const allowed =
			actualRepository.toLowerCase() === repository.toLowerCase() &&
			actualRef.toLowerCase() === ref.toLowerCase();
		assert.equal(allowed, expected, name);
	}
});
