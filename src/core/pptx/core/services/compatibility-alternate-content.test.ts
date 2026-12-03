import { describe, expect, it } from 'vitest';

import { inspectAlternateContentWarnings } from './compatibility-alternate-content';

function collect(tree: unknown, path = '/p:sld'): string[] {
	const paths: string[] = [];
	inspectAlternateContentWarnings(tree, 'slide', 'slide1', path, (warning) =>
		paths.push(warning.xmlPath),
	);
	return paths;
}

const unsupported = (requires: string) => ({
	'mc:AlternateContent': { 'mc:Choice': { '@_Requires': requires }, 'mc:Fallback': {} },
});

describe('inspectAlternateContentWarnings', () => {
	it('reports the path of an unsupported choice inside nested objects and arrays', () => {
		const tree = {
			'p:cSld': {
				'p:spTree': {
					'p:grpSp': [{ 'p:sp': {} }, { 'p:sp': [{}, unsupported('zzz')] }, unsupported('yyy')],
				},
			},
		};
		expect(collect(tree)).toEqual([
			'/p:sld/p:cSld/p:spTree/p:grpSp[1]/p:sp[1]/mc:AlternateContent/mc:Choice',
			'/p:sld/p:cSld/p:spTree/p:grpSp[2]/mc:AlternateContent/mc:Choice',
		]);
	});

	it('reports a choice at the root and ignores scalars and null entries', () => {
		expect(collect({ ...unsupported('zzz'), '@_x': 'text', 'p:nil': null })).toEqual([
			'/p:sld/mc:AlternateContent/mc:Choice',
		]);
		expect(collect(undefined)).toEqual([]);
		expect(collect([null, 'text', unsupported('zzz')], '/root')).toEqual([
			'/root[2]/mc:AlternateContent/mc:Choice',
		]);
	});

	it('does not report legacy VML choices that have a fallback', () => {
		expect(collect({ 'p:a': unsupported('v') })).toEqual([]);
	});
});
