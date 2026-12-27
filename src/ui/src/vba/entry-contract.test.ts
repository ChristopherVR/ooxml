import { existsSync, mkdtempSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import * as controls from '../controls';
import {
	checkEntryImports,
	entryFiles,
	exportedNames,
	importedNames,
	missingImports,
} from '../../scripts/entry-imports.mjs';

const HERE = dirname(fileURLToPath(import.meta.url));
const SRC = resolve(HERE, '..');
const DIST = resolve(SRC, '../dist');

/** The entry's shipped sources (tests and fixtures left out). */
function sources(dir = HERE): string[] {
	return readdirSync(dir, { withFileTypes: true }).flatMap((entry) => {
		const path = join(dir, entry.name);
		if (entry.isDirectory()) return entry.name === '__fixtures__' ? [] : sources(path);
		return /\.ts$/.test(entry.name) && !/\.test\.ts$/.test(entry.name) ? [path] : [];
	});
}

const IMPORT = /(?:import|export)\s*(type\s+)?(?:\{([^}]*)\}|[\w*\s,]+)?\s*from\s*'([^']+)'/g;

describe('ooxml-ui/vba entry contract', () => {
	it('reaches outside src/vba only through the controls entry', () => {
		const outside: string[] = [];
		for (const file of sources())
			for (const [, , , specifier] of readFileSync(file, 'utf8').matchAll(IMPORT)) {
				if (!specifier!.startsWith('.')) continue;
				const target = relative(SRC, resolve(dirname(file), specifier!.replace(/\?raw$/, '')));
				if (!target.startsWith('vba') && target !== 'controls')
					outside.push(`${relative(SRC, file)} -> ${specifier}`);
			}
		expect(outside).toEqual([]);
	});

	it('imports only values the controls entry exports', () => {
		const missing: string[] = [];
		for (const file of sources())
			for (const [, typeOnly, list, specifier] of readFileSync(file, 'utf8').matchAll(IMPORT)) {
				if (typeOnly || !list || !/\/controls$/.test(specifier!)) continue;
				for (const item of list.split(',')) {
					const name = item.trim();
					if (name && !name.startsWith('type ') && !(name in controls)) missing.push(name);
				}
			}
		expect(missing).toEqual([]);
	});

	it('reads the names a bundle imports and the names another exports', () => {
		const entry = `import{a as b,c}from"ooxml-ui/controls";import {d} from 'ooxml-ui/controls';import {e} from "lit";`;
		expect([...importedNames(entry, 'ooxml-ui/controls')]).toEqual(['a', 'c', 'd']);
		const provider =
			'const x = 1; export { x as a, c }; export function d() {} export { y } from "./y";';
		expect([...exportedNames(provider)].sort()).toEqual(['a', 'c', 'd', 'y']);
		expect(missingImports(entry, 'ooxml-ui/controls', provider)).toEqual([]);
		expect(missingImports(entry, 'ooxml-ui/controls', 'export { a }')).toEqual(['c', 'd']);
	});

	it('follows the chunks an entry loads, now or later', () => {
		const dist = mkdtempSync(join(tmpdir(), 'vba-entry-'));
		try {
			writeFileSync(
				join(dist, 'vba.js'),
				`import{a}from"./chunk-A.js";import"./chunk-B.js";const load=()=>import("./form.js");`,
			);
			writeFileSync(join(dist, 'chunk-A.js'), `export{b}from'./chunk-B.js';`);
			writeFileSync(join(dist, 'chunk-B.js'), `import "./vba.js";`);
			writeFileSync(join(dist, 'form.js'), `import {gone} from "ooxml-ui/controls";`);
			writeFileSync(join(dist, 'controls.js'), `export { kept };`);
			expect(entryFiles(dist, 'vba.js').sort()).toEqual([
				...['chunk-A.js', 'chunk-B.js', 'form.js', 'vba.js'],
			]);
			expect(() => checkEntryImports(dist)).toThrow('form.js imports gone');
		} finally {
			rmSync(dist, { recursive: true });
		}
	});

	for (const entry of ['vba.js', 'office-object.js'])
		it.skipIf(!existsSync(join(DIST, entry)))(
			`built: every name ${entry} imports is exported`,
			() => {
				const files = entryFiles(DIST, entry);
				// Each has code that loads later in a chunk of its own.
				expect(files.length).toBeGreaterThan(1);
				const built = readFileSync(join(DIST, 'controls.js'), 'utf8');
				let names = 0;
				for (const file of files) {
					const code = readFileSync(join(DIST, file), 'utf8');
					names += importedNames(code, 'ooxml-ui/controls').size;
					expect(missingImports(code, 'ooxml-ui/controls', built), file).toEqual([]);
				}
				expect(names).toBeGreaterThan(entry === 'vba.js' ? 5 : 0);
			},
		);
});
