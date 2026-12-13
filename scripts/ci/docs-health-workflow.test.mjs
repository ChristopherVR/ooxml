import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { compileFunction } from 'node:vm';

import { parse } from 'yaml';

const workflow = parse(
	readFileSync(new URL('../../.github/workflows/docs-health.yml', import.meta.url), 'utf8'),
);
const { check, report } = workflow.jobs;
const reporter = report.steps.find(({ uses }) => uses?.startsWith('actions/github-script@'));

test('the weekly docs check cannot write issues', () => {
	assert.deepEqual(Object.keys(workflow.on), ['schedule', 'workflow_dispatch']);
	assert.deepEqual(workflow.on.schedule, [{ cron: '23 6 * * 1' }]);
	assert.deepEqual(workflow.permissions, { contents: 'read' });
	assert.deepEqual(check.permissions, { contents: 'read' });

	const checkout = check.steps.find(({ uses }) => uses?.startsWith('actions/checkout@'));
	assert.equal(checkout.with['persist-credentials'], false);
	assert.equal(checkout.with['fetch-depth'], 0);
	const checker = check.steps.find(({ id }) => id === 'check');
	assert.match(checker.run, /node scripts\/checks\/check-docs\.mjs --out docs-health\/report\.md/u);
	assert.match(checker.run, /cat docs-health\/report\.md/u);
});

test('only the issue reporter can write issues, using a bounded named report as data', () => {
	assert.deepEqual(report.needs, ['check']);
	assert.deepEqual(report.permissions, { issues: 'write' });
	assert.equal(report.steps.length, 2);
	assert.ok(report.steps.every(({ run }) => run === undefined));

	const upload = check.steps.find(({ uses }) => uses?.startsWith('actions/upload-artifact@'));
	const [download] = report.steps;
	assert.match(download.uses, /^actions\/download-artifact@[a-f0-9]{40}$/u);
	assert.match(reporter.uses, /^actions\/github-script@[a-f0-9]{40}$/u);
	assert.equal(upload.with.name, 'docs-health-report');
	assert.equal(download.with.name, upload.with.name);
	assert.equal(upload.with.path, 'docs-health/issue-report.md');
	assert.equal(upload.with['if-no-files-found'], 'error');
	assert.equal(download.with.path, 'docs-health');
	assert.ok(check.steps.some(({ run }) => run?.includes('head -c 240000')));
	assert.match(check.outputs.exit_code, /steps\.check\.outputs\.exit_code/u);
	assert.match(reporter.env.EXIT_CODE, /needs\.check\.outputs\.exit_code/u);
});

const heading = '## Documentation health';
const clean = heading + '\n\n0 error(s), 0 warning(s)\n';
const warnings = heading + '\n\n0 error(s), 1 warning(s)\n\n- Review this guide.\n';
const failures = heading + '\n\n1 error(s), 0 warning(s)\n\n- The reference is missing.\n';

/** Run the repository's inline reporter with in-memory filesystem and GitHub API stand-ins. */
async function reportLocally(
	text,
	{ exitCode = '0', existing, size = Buffer.byteLength(text) } = {},
) {
	const requests = [];
	const result = (kind) => async (value) => void requests.push([kind, value]);
	const context = {
		repo: { owner: 'example', repo: 'docs' },
		serverUrl: 'https://example.test',
		runId: 42,
	};
	const github = {
		paginate: async () => (existing ? [{ number: existing }] : []),
		rest: {
			issues: {
				listForRepo() {},
				create: result('create'),
				update: result('update'),
				createComment: result('comment'),
			},
		},
	};
	const fs = {
		lstatSync: (path) => {
			assert.equal(path, 'docs-health/issue-report.md');
			return { isFile: () => true, size };
		},
		readFileSync: (path, encoding) => {
			assert.equal(path, 'docs-health/issue-report.md');
			assert.equal(encoding, 'utf8');
			return text;
		},
	};
	const load = (name) => {
		assert.equal(name, 'node:fs');
		return fs;
	};
	const compile = compileFunction('return (async () => {\n' + reporter.with.script + '\n})();', [
		'require',
		'process',
		'github',
		'context',
	]);
	await compile(load, { env: { EXIT_CODE: exitCode } }, github, context);
	return requests;
}

test('warnings alone create a docs-health issue with the ordinary Markdown report', async () => {
	const calls = await reportLocally(warnings);
	assert.equal(calls.length, 1);
	assert.equal(calls[0][0], 'create');
	assert.deepEqual(calls[0][1].labels, ['docs-health', 'documentation']);
	assert.ok(calls[0][1].body.endsWith(warnings));
});

test('failed checks update the existing issue rather than opening a duplicate', async () => {
	const calls = await reportLocally(failures, { existing: 17, exitCode: '1' });
	assert.equal(calls.length, 1);
	assert.equal(calls[0][0], 'update');
	assert.equal(calls[0][1].issue_number, 17);
	assert.ok(calls[0][1].body.endsWith(failures));
});

test('clean documentation closes the existing issue and does not open a new one', async () => {
	assert.deepEqual(await reportLocally(clean), []);
	const calls = await reportLocally(clean, { existing: 17 });
	assert.deepEqual(
		calls.map(([kind]) => kind),
		['comment', 'update'],
	);
	assert.equal(calls[1][1].state, 'closed');
	assert.equal(calls[1][1].state_reason, 'completed');
});
