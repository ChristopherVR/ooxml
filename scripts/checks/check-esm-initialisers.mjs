#!/usr/bin/env node
/**
 * Checks that no built ESM file declares a top-level `var` it never assigns. esbuild wraps modules
 * of an import cycle in lazy initialisers and hoists their declarations as bare `var` lines; when
 * the bundler's tree shaking then drops an initialiser, a function from that module still ships but
 * calls an `undefined` helper (`escapeAttr2 is not a function`). The bundle that holds such a
 * function works until another bundle imports it from the entry instead of inlining it, which is
 * how the shared-area build exposed one. Source `let x;` stays a `let` and is not reported.
 *
 *   node scripts/checks/check-esm-initialisers.mjs [dist directory]
 */
import { readdirSync, readFileSync, statSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const BARE_VAR = /^var ([A-Za-z_$][\w$]*);$/gm;

function* walk(directory) {
	for (const name of readdirSync(directory)) {
		const path = join(directory, name);
		if (statSync(path).isDirectory()) yield* walk(path);
		else if (path.endsWith('.mjs')) yield path;
	}
}

/** The names `code` declares with a bare top-level `var` and never assigns. */
export function unassignedVars(code) {
	const found = [];
	for (const [, name] of code.matchAll(BARE_VAR)) {
		// Escape every regular-expression metacharacter, the backslash included, not only `$`.
		const escaped = name.replace(/[\\^$.*+?()[\]{}|]/g, '\\$&');
		const assigned = new RegExp(`(^|[^\\w$.])${escaped}\\s*(=[^=>]|\\|\\|=|\\?\\?=|&&=)`, 'm');
		if (!assigned.test(code)) found.push(name);
	}
	return found;
}

/** `[file, name]` of every never-assigned bare `var` below `dist`. */
export function uninitialisedVars(dist) {
	const found = [];
	for (const file of walk(dist)) {
		for (const name of unassignedVars(readFileSync(file, 'utf8'))) found.push([file, name]);
	}
	return found;
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) {
	const dist = resolve(process.argv[2] ?? join(ROOT, 'src/core/dist'));
	const found = uninitialisedVars(dist);
	for (const [file, name] of found) console.error(`${file.replace(dist, 'dist')}: ${name}`);
	if (found.length) process.exit(1);
	console.log('Every hoisted top-level var in the built ESM is assigned.');
}
