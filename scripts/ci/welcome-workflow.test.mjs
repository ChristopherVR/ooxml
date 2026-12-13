import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { test } from 'node:test';
import { compileFunction } from 'node:vm';

import { parse } from 'yaml';

const workflow = parse(
	readFileSync(new URL('../../.github/workflows/welcome.yml', import.meta.url), 'utf8'),
);
const { welcome } = workflow.jobs;
const [step] = welcome.steps;

test('Welcome handles fork PRs with issue-comment permission only and no repository checkout', () => {
	assert.deepEqual(workflow.on.issues.types, ['opened']);
	assert.deepEqual(workflow.on.pull_request_target.types, ['opened']);
	assert.deepEqual(welcome.permissions, { issues: 'write' });
	assert.equal(welcome.steps.length, 1);
	assert.match(step.uses, /^actions\/github-script@[a-f0-9]{40}$/u);
	assert.equal(step.run, undefined);
});

async function welcomeLocally(event, earlier = []) {
	const comments = [];
	const github = {
		rest: {
			search: { issuesAndPullRequests() {} },
			issues: { createComment: async (comment) => void comments.push(comment) },
		},
		paginate: async (_method, request) => {
			assert.equal(request.q, 'repo:example/docs author:contributor');
			return earlier;
		},
	};
	const context = {
		repo: { owner: 'example', repo: 'docs' },
		payload: { [event]: { number: 42, user: { login: 'contributor' } } },
	};
	const report = compileFunction('return (async () => {\n' + step.with.script + '\n})();', [
		'github',
		'context',
		'core',
		'process',
	]);
	await report(github, context, { info() {} }, { env: step.env });
	return comments;
}

test('the first issue and first pull request use the same comment operation with their welcome text', async () => {
	for (const [event, message] of [
		['issue', step.env.ISSUE_MESSAGE],
		['pull_request', step.env.PR_MESSAGE],
	]) {
		assert.deepEqual(await welcomeLocally(event), [
			{ owner: 'example', repo: 'docs', issue_number: 42, body: message },
		]);
	}
});

test('an earlier contribution prevents a duplicate welcome', async () => {
	assert.deepEqual(await welcomeLocally('pull_request', [{ number: 5 }]), []);
});
