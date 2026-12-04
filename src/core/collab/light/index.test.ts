import { readFileSync } from 'node:fs';
import { dirname, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';
import { describe, expect, it } from 'vitest';
import * as collab from '../index';
import * as light from './index';

const HERE = dirname(fileURLToPath(import.meta.url));
// Static value imports and re-exports; `import type` and `export type` load nothing.
const IMPORT = /^(?:import|export)\s+(?!type\b)[^'"]*?from\s+'([^']+)'/gm;

/** Every bare package a module loads, following its relative imports. */
function packagesOf(entry: string): Set<string> {
	const seen = new Set<string>();
	const packages = new Set<string>();
	const pending = [entry];
	while (pending.length) {
		const file = pending.pop()!;
		if (seen.has(file)) continue;
		seen.add(file);
		for (const [, specifier] of readFileSync(file, 'utf8').matchAll(IMPORT)) {
			if (specifier!.startsWith('.')) pending.push(resolve(dirname(file), `${specifier}.ts`));
			else packages.add(specifier!);
		}
	}
	return packages;
}

describe('ooxml-core/collab/light', () => {
	it('loads no part of the collaboration runtime', () => {
		expect([...packagesOf(resolve(HERE, 'index.ts'))]).toEqual([]);
	});

	it('exports the same values as ooxml-core/collab', () => {
		const names = Object.keys(light);
		expect(names.length).toBeGreaterThan(20);
		for (const name of names)
			expect(collab[name as keyof typeof collab], name).toBe(light[name as keyof typeof light]);
	});
});
