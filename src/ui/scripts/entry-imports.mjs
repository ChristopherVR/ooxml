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

/** Throws when dist/vba.js or a chunk of it imports a name dist/controls.js does not export. */
export function checkEntryImports(dist) {
	const controls = readFileSync(join(dist, 'controls.js'), 'utf8');
	for (const file of entryFiles(dist, 'vba.js')) {
		const code = readFileSync(join(dist, file), 'utf8');
		const missing = missingImports(code, 'ooxml-ui/controls', controls);
		if (missing.length)
			throw new Error(
				`dist/${file} imports ${missing.join(', ')}, which ooxml-ui/controls does not export.`,
			);
	}
}
