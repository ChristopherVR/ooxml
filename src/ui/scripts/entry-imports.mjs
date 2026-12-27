// An entry built on another entry of this package (`ooxml-ui/vba` on `ooxml-ui/controls`) imports
// it by name at run time, so a name the other entry stops exporting breaks it only when it loads.
// These helpers read the built files and say which imported names are missing; the build runs
// `checkEntryImports` after bundling and a test runs them on samples (src/vba/entry-contract.test.ts).
import { readFileSync } from 'node:fs';
import { join } from 'node:path';

/** Names `code` imports from `specifier` (`import { a, b as c } from "x"`), as exported there. */
export function importedNames(code, specifier) {
	const names = new Set();
	const quoted = specifier.replace(/[.*+?^${}()|[\]\\/]/g, '\\$&');
	const pattern = new RegExp(String.raw`import\s*\{([^}]*)\}\s*from\s*["']${quoted}["']`, 'g');
	for (const [, list] of code.matchAll(pattern))
		for (const item of list.split(',')) {
			const name = item
				.trim()
				.split(/\s+as\s+/)[0]
				?.trim();
			if (name) names.add(name);
		}
	return names;
}

/**
 * Names an ES module exports: `export { a, b as c }` lists (also re-exports, `export { a } from`)
 * and `export const|function|class` declarations.
 */
export function exportedNames(code) {
	const names = new Set();
	for (const [, list] of code.matchAll(/export\s*\{([^}]*)\}/g))
		for (const item of list.split(',')) {
			const parts = item.trim().split(/\s+as\s+/);
			const name = (parts[1] ?? parts[0])?.trim();
			if (name) names.add(name);
		}
	for (const [, name] of code.matchAll(/export\s+(?:const|let|var|function\*?|class)\s+([\w$]+)/g))
		names.add(name);
	return names;
}

/** The names `entry` imports from `specifier` that `provider` does not export. */
export function missingImports(entry, specifier, provider) {
	const exported = exportedNames(provider);
	return [...importedNames(entry, specifier)].filter((name) => !exported.has(name));
}

/** `entry` and every chunk it reaches in `dist`, by a static or a dynamic import. */
export function entryFiles(dist, entry) {
	const files = new Set([entry]);
	for (const file of files) {
		const code = readFileSync(join(dist, file), 'utf8');
		for (const [, chunk] of code.matchAll(/(?:from|import)\s*(?:\(\s*)?["']\.\/([\w.-]+\.js)["']/g))
			files.add(chunk);
	}
	return [...files];
}

/** The entries built on other entries, and the entries they are built on. */
const BUILT_ON = { 'vba.js': ['controls'], 'office-object.js': ['controls', 'visio'] };

/** Throws when such an entry, or a chunk of it, imports a name the other entry does not export. */
export function checkEntryImports(dist) {
	for (const [entry, providers] of Object.entries(BUILT_ON))
		for (const provider of providers) checkImports(dist, entry, provider);
}

function checkImports(dist, entry, provider) {
	const exported = readFileSync(join(dist, `${provider}.js`), 'utf8');
	for (const file of entryFiles(dist, entry)) {
		const code = readFileSync(join(dist, file), 'utf8');
		const missing = missingImports(code, `ooxml-ui/${provider}`, exported);
		if (missing.length)
			throw new Error(
				`dist/${file} imports ${missing.join(', ')}, which ooxml-ui/${provider} does not export.`,
			);
	}
}
