import assert from 'node:assert/strict';
import path from 'node:path';
import { describe, it } from 'node:test';

import { isAllowedWorktreePath, worktreeAddPaths } from './worktree-guard.mjs';

const root = path.resolve('/repo');
const allowed = (command, cwd = root) =>
	worktreeAddPaths(command, cwd).map((p) => isAllowedWorktreePath(p, root));

describe('worktree guard', () => {
	it('allows a worktree directly under .claude/worktrees', () => {
		assert.deepEqual(allowed('git worktree add --detach .claude/worktrees/fix origin/main'), [
			true,
		]);
		assert.deepEqual(allowed('git worktree add -b feat .claude/worktrees/feat'), [true]);
	});

	it('blocks a worktree beside or outside the checkout', () => {
		assert.deepEqual(allowed('git worktree add ../ooxml-wt origin/main'), [false]);
		assert.deepEqual(
			allowed(`git -C ${root} worktree add --detach ${path.resolve('/elsewhere/wt')} HEAD`),
			[false],
		);
		assert.deepEqual(allowed('bun install && git worktree add ../x'), [false]);
	});

	it('blocks the worktrees folder itself and a worktree nested in a worktree', () => {
		assert.deepEqual(allowed('git worktree add .claude/worktrees'), [false]);
		assert.deepEqual(allowed('git worktree add .claude/worktrees/a/.claude/worktrees/b'), [false]);
	});

	it('ignores other git commands', () => {
		assert.deepEqual(allowed('git worktree list; git worktree remove ../x'), []);
	});
});
