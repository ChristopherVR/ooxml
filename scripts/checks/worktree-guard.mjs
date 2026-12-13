#!/usr/bin/env node
/**
 * Keeps every git worktree of this repository inside the checkout, under `.claude/worktrees/`
 * (AGENTS.md, "Before pushing").
 *
 * As a Claude Code PreToolUse hook (`.claude/settings.json`) it reads the hook's JSON from stdin
 * and blocks a shell command that runs `git worktree add` with a path anywhere else. Exit code 2
 * blocks the call and shows the reason to the agent; anything else lets it through.
 *
 *   node scripts/checks/worktree-guard.mjs < hook.json
 */
import { readFileSync, realpathSync } from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const here = path.dirname(fileURLToPath(import.meta.url));

/** Shell words of `command`, with simple single and double quoting. */
function words(command) {
	const out = [];
	for (const match of command.matchAll(/"((?:[^"\\]|\\.)*)"|'([^']*)'|([^\s;&|]+)|([;&|]+)/gu)) {
		out.push(match[1] ?? match[2] ?? match[3] ?? match[4] ?? '');
	}
	return out;
}

/** A Git Bash drive path (`/d/dev`) as Windows reads it (`d:/dev`); other paths unchanged. */
function nativePath(value, platform = process.platform) {
	return platform === 'win32' ? value.replace(/^\/([a-zA-Z])(?=\/|$)/u, '$1:') : value;
}

const ADD_OPTIONS_WITH_VALUE = new Set(['-b', '-B', '--reason', '--orphan']);

/**
 * The paths `git worktree add` is given in `command`, each resolved against `cwd` (or the `-C`
 * directory the command names).
 */
export function worktreeAddPaths(command, cwd) {
	const tokens = words(command);
	const paths = [];
	for (let i = 0; i < tokens.length; i++) {
		if (tokens[i] !== 'git') continue;
		let dir = cwd;
		let j = i + 1;
		while (tokens[j] === '-C' || tokens[j] === '-c') {
			if (tokens[j] === '-C') dir = path.resolve(dir, nativePath(tokens[j + 1] ?? ''));
			j += 2;
		}
		if (tokens[j] !== 'worktree' || tokens[j + 1] !== 'add') continue;
		for (let k = j + 2; k < tokens.length && !/^[;&|]+$/u.test(tokens[k] ?? ''); k++) {
			const token = tokens[k] ?? '';
			if (ADD_OPTIONS_WITH_VALUE.has(token)) {
				k++;
				continue;
			}
			if (token.startsWith('-')) continue;
			paths.push(path.resolve(dir, nativePath(token)));
			break;
		}
	}
	return paths;
}

/** Whether `target` is inside `<root>/.claude/worktrees/`. */
export function isAllowedWorktreePath(target, root) {
	const base = path.join(root, '.claude', 'worktrees');
	const relative = path.relative(base, target);
	// One folder directly under it: not the checkout itself, not a worktree nested in a worktree.
	return (
		relative !== '' &&
		!relative.includes(path.sep) &&
		!relative.startsWith('..') &&
		!path.isAbsolute(relative)
	);
}

/** The repository root that holds this script, through symlinks and worktrees alike. */
function repositoryRoot() {
	const root = path.resolve(here, '../..');
	// A worktree inside the checkout sits at `<main>/.claude/worktrees/<name>`: allow the main one.
	const nested = /[\\/]\.claude[\\/]worktrees[\\/][^\\/]+$/u.exec(root);
	const main = nested ? root.slice(0, nested.index) : root;
	try {
		return realpathSync(main);
	} catch {
		return main;
	}
}

function main() {
	let input;
	try {
		input = JSON.parse(readFileSync(0, 'utf8'));
	} catch {
		return 0;
	}
	const command = input?.tool_input?.command;
	if (typeof command !== 'string' || !command.includes('worktree')) return 0;
	const cwd = typeof input.cwd === 'string' ? nativePath(input.cwd) : process.cwd();
	const root = repositoryRoot();
	const outside = worktreeAddPaths(command, cwd).filter((p) => !isAllowedWorktreePath(p, root));
	if (outside.length === 0) return 0;
	process.stderr.write(
		`Worktrees of this repository live inside the checkout, under ${path.join(root, '.claude', 'worktrees')} (AGENTS.md). ` +
			`Use \`git worktree add --detach .claude/worktrees/<name> origin/main\` instead of ${outside.join(', ')}.\n`,
	);
	return 2;
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
	process.exitCode = main();
}
