import assert from 'node:assert/strict';
import { test } from 'node:test';

import { parse } from 'yaml';

import {
	cacheUse,
	lintActionSecurity,
	lintWorkflowSecurity,
	lintWorkflowsSecurity,
	privilegedEvents,
} from './workflow-security.mjs';

// The local composite actions the cases call, as the repository's setup action is built.
const ACTIONS = {
	'./.github/actions/setup': {
		inputs: { cache: { default: 'true' } },
		runs: {
			using: 'composite',
			steps: [
				{ uses: 'oven-sh/setup-bun@0000000000000000000000000000000000000000' },
				{
					if: "inputs.cache == 'true'",
					uses: 'actions/cache@0000000000000000000000000000000000000000',
					with: { path: '~/.bun/install/cache', key: 'bun' },
				},
			],
		},
	},
	'./.github/actions/plain': {
		runs: { using: 'composite', steps: [{ run: 'echo plain', shell: 'bash' }] },
	},
};
const readAction = (_root, uses) => ACTIONS[uses] ?? null;

/** The rule names reported for a workflow given as YAML text. */
function rules(text) {
	return lintWorkflowSecurity(parse(text), { file: 'w.yml', root: '.', readAction }).map(
		(finding) => /: ([a-z-]+):/u.exec(finding)?.[1],
	);
}

const CHECKOUT = 'actions/checkout@0000000000000000000000000000000000000000';
const workflow = (on, steps, extra = '') => `
on: ${on}
permissions:
  contents: read
jobs:
  work:
    runs-on: ubuntu-latest
${extra}    steps:
${steps.replace(/^/gmu, '      ')}
`;

test('the repository passes', () => {
	assert.deepEqual(lintWorkflowsSecurity(), []);
});

test('a computed checkout in a privileged job that caches is cache poisoning', () => {
	// The shape of the alerts this check was written for: CI jobs on schedule and
	// workflow_dispatch checked out `needs.plan.outputs.ref` and then ran the caching setup action.
	const computed = `- uses: ${CHECKOUT}\n  with:\n    ref: \${{ needs.plan.outputs.ref }}\n- uses: ./.github/actions/setup\n- run: bun run test`;
	for (const on of ['[schedule]', '[workflow_dispatch]', '{ push: { branches: [main] } }'])
		assert.deepEqual(rules(workflow(on, computed)), ['untrusted-checkout-cache'], on);
	// Not privileged: a pull request runs in its own cache scope, a push to another branch too.
	assert.deepEqual(rules(workflow('[pull_request]', computed)), []);
	assert.deepEqual(rules(workflow('{ push: { branches: [release] } }', computed)), []);
	assert.deepEqual(rules(workflow('{ push: { tags: ["v*"] } }', computed)), []);
	// The triggering commit, a literal branch or a repository variable is not computed.
	for (const ref of ['${{ github.sha }}', 'main', '${{ vars.BASELINE }}'])
		assert.deepEqual(
			rules(workflow('[schedule]', computed.replace('${{ needs.plan.outputs.ref }}', ref))),
			[],
			ref,
		);
	// Without a cache, or with the setup action's cache turned off, nothing can be poisoned.
	assert.deepEqual(
		rules(
			workflow(
				'[schedule]',
				computed.replace('./.github/actions/setup', './.github/actions/plain'),
			),
		),
		[],
	);
	assert.deepEqual(
		rules(
			workflow(
				'[schedule]',
				computed.replace(
					'- uses: ./.github/actions/setup',
					"- uses: ./.github/actions/setup\n  with:\n    cache: 'false'",
				),
			),
		),
		[],
	);
});

test('cache inputs only turn off explicitly guarded steps in a composite', () => {
	const writeCache = { uses: 'actions/cache/save@0000000000000000000000000000000000000000' };
	const readCache = { uses: 'actions/cache/restore@0000000000000000000000000000000000000000' };
	for (const guard of ["inputs.cache == 'true'", "${{ inputs.cache == 'true' }}"]) {
		const cases = [
			[[{ ...writeCache, if: guard }], null],
			[[{ ...writeCache, if: guard }, readCache], 'restore'],
			[[{ ...readCache, if: guard }, writeCache], 'save'],
			[[{ ...writeCache, if: "inputs.mode == 'warm'" }], 'save'],
		];
		for (const [steps, expected] of cases) {
			const toggle = { inputs: { cache: { default: 'false' } }, runs: { steps } };
			const usage = cacheUse({ uses: './toggle' }, '.', () => toggle);
			assert.equal(usage, expected, JSON.stringify(steps));
		}
	}
});

test('sibling calls to a composite resolve their own cache inputs', () => {
	const actions = {
		'./parent': {
			runs: {
				steps: [
					{ uses: './toggle', with: { cache: 'false' } },
					{ uses: './toggle', with: { cache: 'true' } },
				],
			},
		},
		'./toggle': {
			inputs: { cache: { default: 'false' } },
			runs: {
				steps: [
					{
						if: "inputs.cache == 'true'",
						uses: 'actions/cache/save@0000000000000000000000000000000000000000',
					},
				],
			},
		},
	};
	assert.equal(
		cacheUse({ uses: './parent' }, '.', (_, uses) => actions[uses]),
		'save',
	);
});

test('a setup action cache input and a git checkout of a computed ref count too', () => {
	const setupNode = `- uses: actions/setup-node@0000000000000000000000000000000000000000\n  with:\n    cache: npm`;
	assert.deepEqual(
		rules(
			workflow(
				'[workflow_dispatch]',
				`- uses: ${CHECKOUT}\n- env:\n    TARGET: \${{ needs.plan.outputs.sha }}\n  run: git checkout --detach "$TARGET"\n${setupNode}`,
			),
		),
		['untrusted-checkout-cache'],
	);
	assert.deepEqual(
		rules(
			workflow(
				'[workflow_dispatch]',
				`- uses: ${CHECKOUT}\n- run: git checkout \${{ inputs.base }}\n${setupNode}`,
			),
		),
		['untrusted-checkout-cache'],
	);
	assert.deepEqual(
		rules(
			workflow(
				'[workflow_dispatch]',
				`- uses: ${CHECKOUT}\n  with:\n    repository: \${{ env.SOURCE }}\n${setupNode}`,
				'    env:\n      SOURCE: ${{ vars.MIRROR }}\n',
			),
		),
		[],
	);
});

test('pull_request_target and workflow_run jobs only restore caches', () => {
	const save = `- uses: ${CHECKOUT}\n- uses: actions/cache@0000000000000000000000000000000000000000\n  with:\n    path: x\n    key: k`;
	for (const on of ['[pull_request_target]', '{ workflow_run: { workflows: [CI] } }'])
		assert.deepEqual(rules(workflow(on, save)), ['cache-write-from-untrusted-trigger'], on);
	assert.deepEqual(
		rules(
			workflow('[pull_request_target]', save.replace('actions/cache@', 'actions/cache/restore@')),
		),
		[],
	);
});

test('untrusted event fields are never expanded into a script', () => {
	assert.deepEqual(rules(workflow('[issues]', '- run: echo "${{ github.event.issue.title }}"')), [
		'expression-injection',
	]);
	assert.deepEqual(rules(workflow('[pull_request]', '- run: git log "${{ github.head_ref }}"')), [
		'expression-injection',
	]);
	assert.deepEqual(
		rules(
			workflow(
				'[issue_comment]',
				'- uses: actions/github-script@0000000000000000000000000000000000000000\n  with:\n    script: console.log("${{ github.event.comment.body }}")',
			),
		),
		['expression-injection'],
	);
	assert.deepEqual(
		rules(
			workflow(
				'[issues]',
				'- env:\n    TITLE: ${{ github.event.issue.title }}\n  run: echo "$TITLE ${{ github.event.issue.number }}"',
			),
		),
		[],
	);
	assert.deepEqual(
		lintActionSecurity(
			{ runs: { steps: [{ run: 'echo "${{ github.event.pull_request.body }}"' }] } },
			{ file: 'a' },
		).length,
		1,
	);
});

test('every job has a permissions block, its own or the workflow one', () => {
	const bare = parse(workflow('[push]', '- run: echo hi'));
	delete bare.permissions;
	const found = lintWorkflowSecurity(bare, { file: 'w.yml', root: '.', readAction });
	assert.equal(found.length, 1);
	assert.match(found[0], /missing-permissions/u);
	bare.jobs.work.permissions = {};
	assert.deepEqual(lintWorkflowSecurity(bare, { file: 'w.yml', root: '.', readAction }), []);
});

test('privileged events follow the push branch filters', () => {
	assert.deepEqual(privilegedEvents(parse('on: [push, pull_request]')), ['push']);
	assert.deepEqual(
		privilegedEvents(parse("on: { push: { branches: ['release/*'] }, schedule: [] }")),
		['push', 'schedule'],
	);
	assert.deepEqual(
		privilegedEvents(parse('on: { push: { branches-ignore: [main] }, pull_request: {} }')),
		[],
	);
});
