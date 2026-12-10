#!/usr/bin/env node
/**
 * Check that a release changes only workspace versions and sibling ranges in `bun.lock`.
 *
 * Before the frozen install, `--sync-workspaces` copies those fields from the stamped manifests.
 * The check compares the result with the lockfile at a git revision (default `HEAD`) before writing.
 *
 * The release job checks the artifact again against the manifests it stamped independently.
 *
 *   node scripts/checks/check-lockfile-drift.mjs [--sync-workspaces] [--base <rev>] [--file bun.lock]
 */

import { execFileSync } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

/** Parses a `bun.lock` (JSON with trailing commas outside strings). */
export function parseLock(text) {
	return JSON.parse(
		text.replace(/"(?:[^"\\]|\\.)*"|,(?=\s*[}\]])/gu, (token) => (token === ',' ? '' : token)),
	);
}

const DEPENDENCY_FIELDS = [
	'dependencies',
	'devDependencies',
	'optionalDependencies',
	'peerDependencies',
];

/**
 * A copy of the lockfile without what the release job bumps: each workspace package's version and
 * each workspace's ranges on other workspace packages.
 */
export function withoutWorkspaceVersions(lock) {
	const copy = structuredClone(lock);
	const names = siblingNames(copy);
	for (const workspace of Object.values(copy.workspaces ?? {})) {
		delete workspace.version;
		for (const field of DEPENDENCY_FIELDS) {
			const ranges = workspace[field];
			if (!ranges) continue;
			for (const name of Object.keys(ranges)) if (names.has(name)) delete ranges[name];
		}
	}
	return copy;
}

const siblingNames = (lock) =>
	new Set(
		Object.values(lock.workspaces ?? {})
			.map((workspace) => workspace.name)
			.filter(Boolean),
	);

/** Copy release metadata into the workspace block, preserving all other lockfile bytes. */
export function syncWorkspaceMetadata(text, readManifest) {
	const lock = parseLock(text);
	const names = siblingNames(lock);
	for (const [path, workspace] of Object.entries(lock.workspaces)) {
		const manifest = readManifest(path);
		if (!manifest)
			throw new Error(`bun.lock workspace ${JSON.stringify(path)} has no package.json`);
		workspace.version = manifest.version;
		for (const field of DEPENDENCY_FIELDS) {
			const ranges = workspace[field];
			if (!ranges) continue;
			workspace[field] = Object.fromEntries(
				Object.entries(ranges).map(([name, range]) => [
					name,
					names.has(name) ? (manifest[field]?.[name] ?? range) : range,
				]),
			);
		}
	}

	// Bun indents top-level properties two spaces. Keep its trailing commas so ordinary
	// installs keep the same formatting. Splice only this block so package resolutions stay exact.
	const section = /^  "workspaces": \{\r?\n[\s\S]*?^  \},?/mu;
	if (!section.test(text)) throw new Error('Could not locate the workspaces block in bun.lock');
	const block = JSON.stringify(lock.workspaces, null, 2)
		.replace(/([^\s{[])\n(?= *[}\]])/gu, '$1,\n')
		.replace(/\n/gu, '\n  ');
	return text.replace(section, (original) => {
		const lineEnding = original.includes('\r\n') ? '\r\n' : '\n';
		const comma = original.endsWith(',') ? ',' : '';
		return `  "workspaces": ${block.replaceAll('\n', lineEnding)}${comma}`;
	});
}

/**
 * Lockfile paths whose workspace version, or range on another workspace package, is not what the
 * workspace's manifest says. `readManifest(path)` returns the parsed `package.json` of the
 * workspace at `path` (`''` is the root), or null when there is none.
 */
export function workspaceMismatches(lock, readManifest) {
	const names = siblingNames(lock);
	const out = [];
	for (const [path, workspace] of Object.entries(lock.workspaces ?? {})) {
		const at = `bun.lock.workspaces.${path}`;
		const manifest = readManifest(path);
		if (!manifest) {
			out.push(`${at} (no package.json)`);
			continue;
		}
		if (workspace.version !== manifest.version) out.push(`${at}.version`);
		for (const field of DEPENDENCY_FIELDS) {
			for (const name of names) {
				if (workspace[field]?.[name] !== manifest[field]?.[name])
					out.push(`${at}.${field}.${name}`);
			}
		}
	}
	return out;
}

/**
 * Lockfile paths that differ, ignoring workspace versions. Empty when only versions changed. With
 * `readManifest` (see `workspaceMismatches`), the workspace versions and sibling ranges of the
 * current lockfile must also equal the manifests.
 */
export function lockDrift(baseText, currentText, readManifest) {
	const lock = parseLock(currentText);
	const base = withoutWorkspaceVersions(parseLock(baseText));
	const current = withoutWorkspaceVersions(lock);
	const drift = readManifest ? workspaceMismatches(lock, readManifest) : [];
	const walk = (a, b, path) => {
		if (JSON.stringify(a) === JSON.stringify(b)) return;
		const isObject = (value) => value && typeof value === 'object' && !Array.isArray(value);
		if (isObject(a) && isObject(b)) {
			for (const key of new Set([...Object.keys(a), ...Object.keys(b)])) {
				walk(a[key], b[key], `${path}.${key}`);
			}
		} else {
			drift.push(path);
		}
	};
	walk(base, current, 'bun.lock');
	return drift;
}

function main() {
	const argv = process.argv.slice(2);
	const value = (flag, fallback) => (argv.includes(flag) ? argv[argv.indexOf(flag) + 1] : fallback);
	const file = value('--file', 'bun.lock');
	const base = value('--base', 'HEAD');
	const baseText = execFileSync('git', ['show', `${base}:${file}`], {
		encoding: 'utf8',
		maxBuffer: 64 * 1024 * 1024,
	});
	const root = dirname(file);
	const readManifest = (path) => {
		const manifest = join(root, path, 'package.json');
		try {
			return JSON.parse(readFileSync(manifest, 'utf8'));
		} catch (error) {
			if (error?.code === 'ENOENT') return null;
			throw error;
		}
	};
	const original = readFileSync(file, 'utf8');
	const sync = argv.includes('--sync-workspaces');
	const current = sync ? syncWorkspaceMetadata(original, readManifest) : original;
	const drift = lockDrift(baseText, current, readManifest);
	if (drift.length === 0) {
		if (current !== original) writeFileSync(file, current);
		console.log(
			`${file} matches the manifests and differs from ${base} only in workspace versions or sibling ranges.`,
		);
		return;
	}
	console.error(
		`::error::${file} changed beyond workspace versions, or does not match the manifests:`,
	);
	for (const path of drift.slice(0, 50)) console.error(`  ${path}`);
	if (drift.length > 50) console.error(`  ... and ${drift.length - 50} more`);
	process.exit(1);
}

if (process.argv[1] && fileURLToPath(import.meta.url) === resolve(process.argv[1])) main();
