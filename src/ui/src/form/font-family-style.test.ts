import { describe, expect, it } from 'vitest';
import { fontFamilyStyle } from './font-family-style';

describe('fontFamilyStyle', () => {
	it('keeps a plain name or a serialised list as it is', () => {
		expect(fontFamilyStyle('Calibri')).toBe('font-family:Calibri');
		expect(fontFamilyStyle('"Segoe UI", sans-serif')).toBe('font-family:"Segoe UI", sans-serif');
	});

	it('has nothing to show for an empty name', () => {
		expect(fontFamilyStyle(undefined)).toBeUndefined();
		expect(fontFamilyStyle('  ')).toBeUndefined();
		expect(fontFamilyStyle('"\n\\')).toBeUndefined();
	});

	it('keeps a name from adding a declaration', () => {
		const style = fontFamilyStyle('Arial;background:url(https://tracker.test/p.gif)') ?? '';
		expect(style).toBe('font-family:"Arial;background:url(https://tracker.test/p.gif)"');
		// The one value is a quoted string: set on an element it adds no other property.
		const probe = document.createElement('div');
		probe.setAttribute('style', style);
		expect(probe.style.length).toBeLessThanOrEqual(1);
		expect(probe.style.backgroundImage).toBe('');
	});

	it('drops quotes, line breaks and angle brackets that would end the string', () => {
		expect(fontFamilyStyle('A"\n;}x</style>')).toBe('font-family:"A;}x/style"');
	});
});
