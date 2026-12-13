#!/usr/bin/env node
/**
 * Lints the files a change touches, as a hook: oxlint's errors (the repository configuration) and
 * the security lint (`security-lint.mjs`, new findings above its baseline only, and the workflow
 * checks when a workflow or composite action changed).
 *
 * - As a Claude Code PostToolUse hook (`.claude/settings.json`), it reads the hook's JSON from stdin
 *   and lints the file the edit wrote. A finding exits 2, which hands the report back to the agent
 *   to fix before it goes on.
 * - As a git pre-commit hook (`node scripts/lint/lint-changed.mjs --staged` in
 *   `$(git rev-parse --git-common-dir)/hooks/pre-commit`), it lints the staged files and exits 1.
 * - With file arguments it lints those files.
 */
import { spawnSync } from 'node:child_process';
import { existsSync, readFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '../..');
const LINTED = /\.(?:[cm]?[jt]sx?)$/;
// Workflows and composite actions: only the security lint reads them (workflow-security.mjs).
const WORKFLOW = /^\.github\/(?:workflows\/[^/]+|actions\/[^/]+\/action)\.ya?ml$/;
const args = process.argv.slice(2);
const hook = !process.stdin.isTTY && !args.length;

function stdinFiles() {
	let input;
	try {
		input = JSON.parse(readFileSync(0, 'utf8') || '{}');
	} catch {
		return [];
	}
	const tool = input.tool_input ?? {};
	return [tool.file_path, tool.notebook_path].filter((file) => typeof file === 'string');
}

function stagedFiles() {
	const out = spawnSync('git', ['diff', '--cached', '--name-only', '--diff-filter=ACMR', '-z'], {
		cwd: root,
		encoding: 'utf8',
	});
	return out.stdout.split('\0').filter(Boolean);
}

const requested = args.includes('--staged')
	? stagedFiles()
	: args.length
		? args.filter((arg) => !arg.startsWith('--'))
		: hook
			? stdinFiles()
			: [];
const resolved = requested
	.map((file) => path.resolve(root, file))
	.filter((file) => existsSync(file));
// A worktree inside this checkout (`.claude/worktrees/<name>`, see AGENTS.md) has its own
// configuration and baseline: its own copy of this script lints its files.
const NESTED = /^\.claude\/worktrees\/[^/]+\//;
const nested = new Map();
for (const file of resolved) {
	const relative = path.relative(root, file).replaceAll('\\', '/');
	const worktree = NESTED.exec(relative)?.[0];
	if (worktree) nested.set(worktree, [...(nested.get(worktree) ?? []), file]);
}
let nestedFailed = false;
for (const [worktree, worktreeFiles] of nested) {
	const script = path.join(root, worktree, 'scripts/lint/lint-changed.mjs');
	if (!existsSync(script)) continue;
	const run = spawnSync(process.execPath, [script, ...worktreeFiles], {
		cwd: path.join(root, worktree),
		encoding: 'utf8',
	});
	if (run.status !== 0) {
		console.error(`${run.stdout}${run.stderr}`.trim());
		nestedFailed = true;
	}
}
const files = resolved
	.map((file) => path.relative(root, file).replaceAll('\\', '/'))
	.filter((file) => !NESTED.test(file))
	.filter((file) => LINTED.test(file) || WORKFLOW.test(file))
	// Files outside this checkout (another worktree, the scratchpad) are not ours to lint here.
	.filter((file) => !file.startsWith('..') && !path.isAbsolute(file))
	.filter((file) => !/(?:^|\/)(?:dist|node_modules|__fixtures__)\//.test(file));
if (!files.length) process.exit(nestedFailed ? (hook ? 2 : 1) : 0);

const oxlint = path.join(
	path.dirname(createRequire(import.meta.url).resolve('oxlint/package.json')),
	'bin',
	'oxlint',
);
// The root configuration, as `bun run lint` applies it (the viewers keep their own lint).
const general = files.filter(
	(file) => LINTED.test(file) && !/^viewers\/(?:docx|pptx|xlsx|visio|teams)\//.test(file),
);
const reports = [];
if (general.length) {
	const run = spawnSync(process.execPath, [oxlint, '--quiet', ...general], {
		cwd: root,
		encoding: 'utf8',
	});
	if (run.status !== 0) reports.push(`${run.stdout}${run.stderr}`.trim());
}
const security = spawnSync(process.execPath, [path.join(here, 'security-lint.mjs'), ...files], {
	cwd: root,
	encoding: 'utf8',
});
if (security.status !== 0) reports.push(`${security.stdout}${security.stderr}`.trim());
else if (/now lower than recorded/.test(security.stderr)) console.error(security.stderr.trim());

if (reports.length || nestedFailed) {
	if (reports.length) console.error(reports.join('\n\n'));
	process.exit(hook ? 2 : 1);
}
