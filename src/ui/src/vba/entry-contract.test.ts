import { existsSync, readdirSync, readFileSync } from 'node:fs';
import { dirname, join, relative, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import * as controls from '../controls';
import { exportedNames, importedNames, missingImports } from '../../scripts/entry-imports.mjs';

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

	it.skipIf(!existsSync(join(DIST, 'vba.js')))(
		'built: every name vba.js imports is exported',
		() => {
			const vba = readFileSync(join(DIST, 'vba.js'), 'utf8');
			const built = readFileSync(join(DIST, 'controls.js'), 'utf8');
			expect(importedNames(vba, 'ooxml-ui/controls').size).toBeGreaterThan(5);
			expect(missingImports(vba, 'ooxml-ui/controls', built)).toEqual([]);
		},
	);
});
