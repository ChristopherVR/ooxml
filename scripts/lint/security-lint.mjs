#!/usr/bin/env node
/**
 * Security lint: the code scanning patterns of `security.oxlintrc.json` (the `security` plugin and
 * eslint-plugin-regexp), held to a baseline that may only shrink.
 *
 *   node scripts/lint/security-lint.mjs                 every tracked file; fails on a new finding
 *                                                       and on a baseline entry that is now lower
 *   node scripts/lint/security-lint.mjs a.ts b.mjs      only these files (hooks); new findings only
 *   node scripts/lint/security-lint.mjs --update        rewrite the baseline after fixing findings
 *   --format=github                                     print new findings as workflow annotations
 *
 * A full run, or one given a workflow or composite action under `.github/`, also runs the workflow
 * checks of `workflow-security.mjs` (YAML, which oxlint does not read). Those have no baseline: the
 * tree passes them, so any finding fails.
 *
 * The baseline (`security-baseline.json`) counts each rule's findings per file, so a line moving in
 * a file never fails the check, and a new finding of a rule in a file that already had one does.
 * `--update` refuses to record more findings than the baseline has; fix them instead (see
 * `docs/project/security-lint.md`).
 */
import { spawnSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { createRequire } from 'node:module';
import path from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

import { main as workflowSecurity } from './workflow-security.mjs';

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, '../..');
const CONFIG = path.join(here, 'security.oxlintrc.json');
export const BASELINE = path.join(here, 'security-baseline.json');
const LINTED = /\.(?:[cm]?[jt]sx?)$/;
/** The workflow files `workflow-security.mjs` checks. */
export const WORKFLOW = /^\.github\/(?:workflows\/[^/]+|actions\/[^/]+\/action)\.ya?ml$/;

const slash = (file) => file.replaceAll('\\', '/');

/** `{ file: { rule: count } }` from oxlint's JSON diagnostics, keeping only `keep(file)`. */
export function countFindings(diagnostics, keep = () => true) {
	// Records without a prototype: a file or rule name is only ever a key.
	const counts = Object.create(null);
	for (const d of diagnostics) {
		const file = slash(d.filename);
		if (!keep(file)) continue;
		const rules = (counts[file] ??= Object.create(null));
		rules[d.code] = (rules[d.code] ?? 0) + 1;
	}
	return counts;
}

/**
 * Compares findings with the baseline. `grown` lists file and rule pairs with more findings than
 * the baseline allows; `shrunk` those with fewer (only for the files in `scope`, or every file).
 */
export function compareFindings(baseline, current, scope) {
	const grown = [];
	const shrunk = [];
	const files = new Set([...Object.keys(current), ...(scope ? [] : Object.keys(baseline))]);
	for (const file of [...files].sort()) {
		const rules = new Set([
			...Object.keys(current[file] ?? {}),
			...Object.keys(baseline[file] ?? {}),
		]);
		for (const rule of [...rules].sort()) {
			const now = current[file]?.[rule] ?? 0;
			const allowed = baseline[file]?.[rule] ?? 0;
			if (now > allowed) grown.push({ file, rule, now, allowed });
			else if (now < allowed && (!scope || scope.has(file)))
				shrunk.push({ file, rule, now, allowed });
		}
	}
	return { grown, shrunk };
}

/** The baseline as stable, sorted JSON. */
export function formatBaseline(counts) {
	const sorted = {};
	for (const file of Object.keys(counts).sort()) {
		const rules = Object.entries(counts[file]).filter(([, n]) => n > 0);
		if (rules.length)
			sorted[file] = Object.fromEntries(rules.sort(([a], [b]) => a.localeCompare(b)));
	}
	return `${JSON.stringify(sorted, null, '\t')}\n`;
}

function trackedFiles() {
	const out = spawnSync('git', ['ls-files', '-z'], {
		cwd: root,
		encoding: 'utf8',
		maxBuffer: 256 * 1024 * 1024,
	});
	if (out.status !== 0) throw new Error(`git ls-files failed: ${out.stderr || out.error}`);
	return new Set(out.stdout.split('\0').filter((file) => LINTED.test(file)));
}

/** Runs oxlint on `targets` (paths relative to the root) and returns its diagnostics. */
function lint(targets) {
	const oxlint = path.join(
		path.dirname(createRequire(import.meta.url).resolve('oxlint/package.json')),
		'bin',
		'oxlint',
	);
	const run = spawnSync(
		process.execPath,
		[oxlint, '-c', CONFIG, '--disable-nested-config', '--format=json', ...targets],
		{ cwd: root, encoding: 'utf8', maxBuffer: 256 * 1024 * 1024 },
	);
	const start = run.stdout.indexOf('{');
	if (start < 0) throw new Error(`oxlint gave no report:\n${run.stderr || run.stdout}`);
	return JSON.parse(run.stdout.slice(start)).diagnostics;
}

function readBaseline() {
	try {
		return JSON.parse(readFileSync(BASELINE, 'utf8'));
	} catch (error) {
		if (error.code === 'ENOENT') return {};
		throw error;
	}
}

function main(argv) {
	const files = argv.filter((arg) => !arg.startsWith('--'));
	const relative = files.map((file) => slash(path.relative(root, path.resolve(file))));
	const workflows =
		argv.includes('--update') || (files.length && !relative.some((file) => WORKFLOW.test(file)))
			? 0
			: workflowSecurity({ github: argv.includes('--format=github') });
	return Math.max(workflows, lintSources(argv, files, relative));
}

function lintSources(argv, files, relative) {
	const update = argv.includes('--update');
	const github = argv.includes('--format=github');
	const tracked = trackedFiles();
	let targets;
	let scope;
	if (files.length) {
		scope = new Set(relative.filter((file) => LINTED.test(file) && !file.startsWith('..')));
		targets = [...scope];
		if (!targets.length) return 0;
	} else {
		// The tracked top-level entries, so an untracked worktree or checkout inside this one is skipped.
		targets = [...new Set([...tracked].map((file) => file.split('/')[0]))].sort();
	}
	const diagnostics = lint(targets);
	const keep = scope ? (file) => scope.has(file) : (file) => tracked.has(file);
	const current = countFindings(diagnostics, keep);
	const baseline = readBaseline();
	const { grown, shrunk } = compareFindings(baseline, current, scope);

	if (update) {
		if (grown.length && !argv.includes('--allow-growth')) {
			console.error('security-lint: --update will not record new findings; fix these first:');
			for (const g of grown) console.error(`  ${g.file}: ${g.rule} ${g.allowed} -> ${g.now}`);
			return 1;
		}
		writeFileSync(BASELINE, formatBaseline(current));
		console.log(`security-lint: baseline written (${Object.keys(current).length} files).`);
		return 0;
	}

	const fresh = new Set(grown.map((g) => `${g.file}\0${g.rule}`));
	for (const d of diagnostics) {
		const file = slash(d.filename);
		if (!fresh.has(`${file}\0${d.code}`) || !keep(file)) continue;
		const span = d.labels?.[0]?.span ?? {};
		if (github) {
			console.log(
				`::error file=${file},line=${span.line ?? 1},col=${span.column ?? 1},title=${d.code}::${d.message}`,
			);
		} else {
			console.error(`${file}:${span.line ?? 1}:${span.column ?? 1}  ${d.code}  ${d.message}`);
		}
	}
	if (grown.length) {
		console.error(
			`\nsecurity-lint: ${grown.length} new finding(s) above the baseline. Fix them; the rules ` +
				'mirror code scanning alerts (docs/project/security-lint.md).',
		);
		for (const g of grown) {
			console.error(`  ${g.file}: ${g.rule} (${g.now}, baseline ${g.allowed})`);
		}
	}
	if (shrunk.length) {
		console.error(
			`\nsecurity-lint: ${shrunk.length} baseline entr${shrunk.length === 1 ? 'y is' : 'ies are'} ` +
				'now lower than recorded. Run `node scripts/lint/security-lint.mjs --update` and commit ' +
				'the smaller baseline:',
		);
		for (const s of shrunk) console.error(`  ${s.file}: ${s.rule} ${s.allowed} -> ${s.now}`);
	}
	if (!grown.length && !shrunk.length) {
		const total = Object.values(current).reduce(
			(sum, rules) => sum + Object.values(rules).reduce((a, b) => a + b, 0),
			0,
		);
		console.log(`security-lint: no new findings (${total} baselined).`);
	}
	// Checking a few files (a hook), a smaller count is good news to record, not a failure.
	return grown.length || (shrunk.length && !scope) ? 1 : 0;
}

if (process.argv[1] && import.meta.url === pathToFileURL(path.resolve(process.argv[1])).href) {
	process.exitCode = main(process.argv.slice(2));
}
