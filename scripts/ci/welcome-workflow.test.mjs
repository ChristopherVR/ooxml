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

test('Welcome greets fork PRs after their hygiene run, with no repository checkout', () => {
	assert.deepEqual(Object.keys(workflow.on), ['issues', 'workflow_run']);
	assert.deepEqual(workflow.on.issues.types, ['opened']);
	assert.deepEqual(workflow.on.workflow_run, { workflows: ['PR hygiene'], types: ['completed'] });
	assert.deepEqual(welcome.permissions, { issues: 'write', 'pull-requests': 'read' });
	assert.equal(welcome.steps.length, 1);
	assert.match(step.uses, /^actions\/github-script@[a-f0-9]{40}$/u);
	assert.equal(step.run, undefined);
});

const run = {
	head_sha: 'c0ffee',
	head_branch: 'patch',
	head_repository: { owner: { login: 'contributor' } },
};

async function welcomeLocally(event, { earlier = [], comments = [], type = 'User', sha } = {}) {
	const posted = [];
	const item = { number: 42, user: { login: 'contributor', type }, head: { sha: sha ?? 'c0ffee' } };
	const rest = {
		search: { issuesAndPullRequests() {} },
		pulls: { list() {} },
		issues: {
			listComments() {},
			createComment: async (comment) => void posted.push(comment),
		},
	};
	const paginate = async (method, request) => {
		if (method === rest.pulls.list) {
			assert.equal(request.head, 'contributor:patch');
			return [{ ...item, number: 41, head: { sha: 'other' } }, item];
		}
		if (method === rest.issues.listComments) {
			assert.equal(request.issue_number, 42);
			return comments;
		}
		assert.equal(request.q, 'repo:example/docs author:contributor');
		return earlier;
	};
	const context = {
		repo: { owner: 'example', repo: 'docs' },
		payload: event === 'issue' ? { issue: item } : { workflow_run: run },
	};
	const greet = compileFunction('return (async () => {\n' + step.with.script + '\n})();', [
		'github',
		'context',
		'core',
		'process',
	]);
	await greet({ rest, paginate }, context, { info() {} }, { env: step.env });
	return posted;
}

test('the first issue and first pull request each get their own welcome text', async () => {
	for (const [event, message] of [
		['issue', step.env.ISSUE_MESSAGE],
		['pull_request', step.env.PR_MESSAGE],
	]) {
		assert.deepEqual(await welcomeLocally(event), [
			{ owner: 'example', repo: 'docs', issue_number: 42, body: message },
		]);
	}
});

test('an earlier contribution, a bot and a head that has moved on get no welcome', async () => {
	assert.deepEqual(await welcomeLocally('pull_request', { earlier: [{ number: 5 }] }), []);
	assert.deepEqual(await welcomeLocally('issue', { type: 'Bot' }), []);
	assert.deepEqual(await welcomeLocally('pull_request', { type: 'Bot' }), []);
	assert.deepEqual(await welcomeLocally('pull_request', { sha: 'newer' }), []);
});

test('a later push to the pull request does not greet its author again', async () => {
	const greeting = { user: { type: 'Bot' }, body: step.env.PR_MESSAGE };
	assert.deepEqual(await welcomeLocally('pull_request', { comments: [greeting] }), []);
	const quoted = { user: { type: 'User' }, body: step.env.PR_MESSAGE };
	assert.equal((await welcomeLocally('pull_request', { comments: [quoted] })).length, 1);
});
