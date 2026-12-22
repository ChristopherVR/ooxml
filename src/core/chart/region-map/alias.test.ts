import { describe, expect, it, vi } from 'vitest';

import { resolveRegionCode } from './alias';

describe('resolveRegionCode', () => {
	it('knows a region by its name in the language of the chart', () => {
		expect(resolveRegionCode('Deutschland', 'de-DE')).toBe('DE');
		expect(resolveRegionCode(' ESPAÑA ', 'es')).toBe('ES');
		expect(resolveRegionCode('Espan\u0303a', 'es')).toBe('ES');
		expect(resolveRegionCode('日本', 'ja-JP')).toBe('JP');
		expect(resolveRegionCode('TÜRKİYE', 'tr-TR')).toBe('TR');
		expect(resolveRegionCode('Türkiye', 'tr-TR')).toBe('TR');
	});

	it('keeps codes and English names in every culture, and other languages out', () => {
		expect(resolveRegionCode('Germany', 'fr-FR')).toBe('DE');
		expect(resolveRegionCode('usa', 'ja')).toBe('US');
		expect(resolveRegionCode('Deutschland')).toBeUndefined();
		expect(resolveRegionCode('Deutschland', 'fr-FR')).toBeUndefined();
	});

	it('ignores a culture that is no language tag and names of object members', () => {
		expect(resolveRegionCode('France', 'not a culture')).toBe('FR');
		expect(resolveRegionCode('Frankreich', 'not a culture')).toBeUndefined();
		expect(resolveRegionCode('constructor', 'de-DE')).toBeUndefined();
	});

	it('answers in no other language where the runtime has no names in the culture', () => {
		const supported = vi.spyOn(Intl.DisplayNames, 'supportedLocalesOf').mockReturnValue([]);
		try {
			expect(resolveRegionCode('Frankreich', 'de-x-unknown')).toBeUndefined();
		} finally {
			supported.mockRestore();
		}
	});

	it('answers alike however many cultures files name', () => {
		for (let i = 0; i < 40; i++) resolveRegionCode('x', `de-x-c${i}`);
		expect(resolveRegionCode('Frankreich', 'de-DE')).toBe('FR');
	});
});
