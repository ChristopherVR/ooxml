import { describe, expect, it } from 'vitest';
import { filesReaching, SHARED_AREAS, starExported } from './shared-area-entries';

const names = (files: Set<string>) =>
	[...files].map((file) => file.slice(file.lastIndexOf('geometry') + 'geometry/'.length));

describe('shared area entries', () => {
	it('redirects only the geometry files that reach the preset shape data', () => {
		const heavy = names(filesReaching('geometry', SHARED_AREAS.get('geometry') as RegExp));
		expect(heavy).toContain('preset-shape-evaluator');
		expect(heavy).toContain('preset-shape-definitions-misc');
		// Small helpers other products use alone stay inlined.
		expect(heavy).not.toContain('affine');
		expect(heavy).not.toContain('snap-guides');
	});

	it('follows export-star chains from the area index only', () => {
		const exported = names(starExported('geometry'));
		expect(exported).toContain('preset-shape-evaluator');
		expect(exported).toContain('index');
		// `indexed` is exported by name (`export { at }`), so a deep import of it is not redirected.
		expect(exported).not.toContain('indexed');
	});

	it('keeps areas that import the redirected ones out of the list', () => {
		expect([...SHARED_AREAS.keys()].sort()).toEqual(['diagram', 'geometry']);
	});
});
