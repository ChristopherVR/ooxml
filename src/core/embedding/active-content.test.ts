import { describe, expect, it } from 'vitest';
import { resolveActiveContent, type ActiveContentCustomization } from './active-content';

const loose = (value: object) => resolveActiveContent(value as ActiveContentCustomization);

describe('resolveActiveContent', () => {
	it('asks before macros, allows linked macros and follows the user for ActiveX by default', () => {
		const defaults = { macros: 'prompt', linkedMacros: true, activeX: 'user' };
		for (const input of [undefined, null, {}, { fileOrigin: 'local' as const }])
			expect(resolveActiveContent(input)).toEqual(defaults);
		expect(loose({ fileOrigin: null, linkedMacros: null, activeX: null })).toEqual(defaults);
	});

	it('takes each choice of the host', () => {
		expect(resolveActiveContent({ linkedMacros: false, activeX: 'prompt' })).toEqual({
			macros: 'prompt',
			linkedMacros: false,
			activeX: 'prompt',
		});
		expect(resolveActiveContent({ activeX: 'off' }).activeX).toBe('off');
	});

	it('turns everything off for a file from the internet and for disable-macros', () => {
		const wishes = { linkedMacros: true, activeX: 'prompt' } as const;
		expect(resolveActiveContent({ ...wishes, fileOrigin: 'internet' })).toEqual({
			macros: 'blocked',
			linkedMacros: false,
			activeX: 'off',
		});
		expect(resolveActiveContent({ ...wishes, fileOrigin: 'internet' }, true).macros).toBe('off');
		expect(resolveActiveContent(wishes, true)).toEqual({
			macros: 'off',
			linkedMacros: false,
			activeX: 'off',
		});
	});

	it('reads an unknown value as the strict one', () => {
		expect(loose({ fileOrigin: 'Internet' }).macros).toBe('blocked');
		expect(loose({ fileOrigin: '' }).macros).toBe('blocked');
		expect(loose({ linkedMacros: 'yes' }).linkedMacros).toBe(false);
		expect(loose({ activeX: 'on' }).activeX).toBe('off');
	});
});
