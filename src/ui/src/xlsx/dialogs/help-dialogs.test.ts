import { describe, expect, it } from 'vitest';
import { STRINGS } from 'ooxml-core/xlsx/ui';
import { SUPPORTED_FEATURES, UNSUPPORTED_FEATURES } from './help-dialogs';

describe('Feature Status lists', () => {
	it('translates every entry and lists none as both supported and missing', () => {
		const all = [...SUPPORTED_FEATURES, ...UNSUPPORTED_FEATURES];
		expect(all.filter((item) => !Object.hasOwn(STRINGS.en, item))).toEqual([]);
		const supported = new Set<string>(SUPPORTED_FEATURES);
		expect(UNSUPPORTED_FEATURES.filter((item) => supported.has(item))).toEqual([]);
	});
});
