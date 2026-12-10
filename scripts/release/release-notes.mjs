/**
 * Adapted from ChristopherVR/pptx-viewer scripts/release/release-notes.mjs (Apache-2.0). Candidate for
 * centralisation: only the package tables and URLs differ between the repos.
 *
 * Single source of truth for a package's "what's new in this release" notes.
 *
 * Usage: `node scripts/release/release-notes.mjs <key>` where <key> is a package key in
 * release-plan.json (core, ui).
 * Prints the release-body markdown to stdout.
 *
 * A major release with hand-written notes in `docs/releases/<name>/notes/` gets the
 * package's share of them above the commit list (see major-notes.mjs), the
 * same block the release workflow writes into its CHANGELOG.md. The commit
 * list comes from git-cliff,
 * scoped to the package's include paths and tag pattern, rendering the
 * unreleased section for the pending tag. Because release-plan.mjs releases a
 * package whenever any of its files changed (not only on conventional commits),
 * git-cliff can legitimately produce a heading-only, bullet-free section; when
 * that happens we fall back to a raw commit list over the package's baseline so
 * the release notes are never empty (the historical bug: a bullet-free section
 * left the GitHub release showing only the pruned-history footer).
 *
 * A package whose changelog has a hand-written section for this version (see
 * crafted-changelogs.mjs) gets that section's body instead, and git-cliff is not
 * run. The workflow dates the section before this runs, so the committed file
 * (`git show HEAD:<changelog>`), where it still reads `Unreleased`, is checked too.
 */
import { execFileSync } from 'node:child_process';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

import { craftedNotes } from './crafted-changelogs.mjs';
import { RELEASE_NOTES_LINK } from './latest-post.mjs';
import { packageBlocks, releaseBody } from './major-notes.mjs';

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '../..');

function loadPackage(key) {
	const plan = JSON.parse(readFileSync(join(ROOT, 'release-plan.json'), 'utf8'));
	const pkg = plan.packages[key];
	if (!pkg) {
		throw new Error(
			`Unknown package key "${key}" (expected one of ${Object.keys(plan.packages).join(', ')})`,
		);
	}
	return pkg;
}

/** The git-cliff bun.lock pins, as installed in the root node_modules (never fetched at run time). */
const GIT_CLIFF = join(
	ROOT,
	'node_modules',
	'.bin',
	process.platform === 'win32' ? 'git-cliff.exe' : 'git-cliff',
);

/**
 * Render the git-cliff section for the pending tag, or '' if it fails.
 *
 * Runs git-cliff via execFileSync with an argument array, so no shell is
 * involved and no interpolated value can be shell-interpreted.
 */
function cliffSection(pkg) {
	const includeArgs = pkg.includePaths.flatMap((p) => ['--include-path', p]);
	const args = [
		'--config',
		'cliff.toml',
		'--tag-pattern',
		`^${pkg.npm}@`,
		...includeArgs,
		'--unreleased',
		'--tag',
		pkg.tag,
		'--strip',
		'all',
	];
	try {
		return execFileSync(GIT_CLIFF, args, {
			cwd: ROOT,
			encoding: 'utf8',
			stdio: ['ignore', 'pipe', 'ignore'],
		}).trim();
	} catch {
		return '';
	}
}

/** True when the section carries at least one bullet (real, renderable notes). */
function hasBullets(section) {
	return /^\s*[-*]\s/mu.test(section);
}

/** Raw commit list over the package baseline, for the empty-section fallback. */
function commitFallback(pkg) {
	const dirs = pkg.includePaths.map((p) => p.replace(/\/\*\*$/u, ''));
	if (!pkg.baseline) {
		return '### Changes\n\n- Initial release.';
	}
	let log = '';
	try {
		log = execFileSync(
			'git',
			['log', '--no-merges', '--format=- %s (%h)', `${pkg.baseline}..HEAD`, '--', ...dirs],
			{ cwd: ROOT, encoding: 'utf8' },
		);
	} catch {
		log = '';
	}
	const lines = log
		.split('\n')
		.filter((l) => l.trim().length > 0)
		.filter((l) => !/chore\(release\)|\[skip ci\]/u.test(l));
	if (lines.length === 0) {
		return '### Changes\n\n- Maintenance and internal updates.';
	}
	return `### Changes\n\n${lines.join('\n')}`;
}

/** The package's changelog as committed at HEAD, or '' when it is not tracked there. */
function committedChangelog(pkg) {
	try {
		return execFileSync('git', ['show', `HEAD:${pkg.changelog}`], {
			cwd: ROOT,
			encoding: 'utf8',
			stdio: ['ignore', 'pipe', 'ignore'],
		});
	} catch {
		return '';
	}
}

function main() {
	const key = process.argv[2];
	if (!key) {
		process.stderr.write('usage: node scripts/release/release-notes.mjs <key>\n');
		process.exit(2);
	}
	const pkg = loadPackage(key);
	const changelog = join(ROOT, pkg.changelog);
	let text = '';
	try {
		text = readFileSync(changelog, 'utf8');
	} catch (error) {
		if (error?.code !== 'ENOENT') throw error;
	}
	const crafted = craftedNotes(pkg, [text, committedChangelog(pkg)]);
	if (crafted) {
		// Every GitHub release body opens with the link to the illustrated notes across packages.
		process.stdout.write(`${RELEASE_NOTES_LINK}\n${crafted}\n`);
		return;
	}
	const section = cliffSection(pkg);
	const notes = hasBullets(section) ? section : commitFallback(pkg);
	const { blocks } = packageBlocks(ROOT, pkg, text);
	process.stdout.write(`${RELEASE_NOTES_LINK}\n${releaseBody(notes, blocks).trimEnd()}\n`);
}

main();
