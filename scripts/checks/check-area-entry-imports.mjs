#!/usr/bin/env node
/**
 * Checks that every named import a built ESM file makes from a published `ooxml-core/<area>` entry
 * is a name that entry exports. The core build takes the leaf areas (`SHARED_AREAS` in
 * `src/core/scripts/shared-area-entries.ts`) from their entries instead of inlining a copy, so a
 * deep import of a name the area index does not export would only fail when the file loads.
 *
 *   node scripts/checks/check-area-entry-imports.mjs [dist directory]
 */
import { existsSync, readdirSync, readFileSync, statSync } from 'node:fs';
import { dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..');
const IMPORT = /\b(?:import|export)\s*\{([^}]*)\}\s*from\s*['"]ooxml-core\/([\w/-]+)['"]/g;
/** A default import (`import x from`, `import x, { y } from`), which an entry never provides. */
const DEFAULT_IMPORT =
	/\bimport\s+([\w$]+)\s*(?:,\s*\{[^}]*\})?\s*from\s*['"]ooxml-core\/([\w/-]+)['"]/g;
const FROM = /\bexport\s*\*\s*from\s*['"](\.{1,2}\/[^'"]+)['"]/g;
const LIST = /\bexport\s*\{([^}]*)\}(?:\s*from\s*['"](\.{1,2}\/[^'"]+)['"])?/g;

function* walk(directory) {
	for (const name of readdirSync(directory)) {
		const path = join(directory, name);
		if (statSync(path).isDirectory()) yield* walk(path);
		else if (path.endsWith('.mjs')) yield path;
	}
}

const names = (list) =>
	list
		.split(',')
		.map((part) => part.trim())
		.filter(Boolean)
		.map((part) => part.replace(/^type\s+/, ''));

/** The names `file` exports, followed through its `export * from` and `export { } from` files. */
export function exportsOf(file, seen = new Set()) {
	if (seen.has(file)) return new Set();
	seen.add(file);
	let code;
	try {
		code = readFileSync(file, 'utf8');
	} catch (error) {
		if (error?.code === 'ENOENT') return new Set();
		throw error;
	}
	const out = new Set();
	for (const [, list] of code.matchAll(LIST)) {
		for (const part of names(list)) out.add(part.split(/\s+as\s+/).pop());
	}
	for (const [, from] of code.matchAll(FROM))
		for (const name of exportsOf(resolve(dirname(file), from), seen)) out.add(name);
	return out;
}

/** `[file, name]` of every import from an entry that the entry does not export. */
export function missingImports(dist) {
	const cache = new Map();
	const missing = [];
	for (const file of walk(dist)) {
		const code = readFileSync(file, 'utf8');
		for (const [, name, area] of code.matchAll(DEFAULT_IMPORT))
			missing.push([file, `${area}: default import ${name}`]);
		for (const [, list, area] of code.matchAll(IMPORT)) {
			const index = join(dist, area, 'index.mjs');
			const entry = existsSync(index) ? index : join(dist, `${area}.mjs`);
			if (!cache.has(area)) cache.set(area, exportsOf(entry));
			const available = cache.get(area);
			for (const name of names(list)) {
				const imported = name.split(/\s+as\s+/)[0];
				if (!available.has(imported)) missing.push([file, `${area}: ${imported}`]);
			}
		}
	}
	return missing;
}

if (import.meta.url === pathToFileURL(process.argv[1] ?? '').href) {
	const dist = resolve(process.argv[2] ?? join(ROOT, 'src/core/dist'));
	const missing = missingImports(dist);
	for (const [file, what] of missing) console.error(`${file.replace(dist, 'dist')}: ${what}`);
	if (missing.length) process.exit(1);
	console.log('Every named import from an ooxml-core entry is exported by it.');
}
