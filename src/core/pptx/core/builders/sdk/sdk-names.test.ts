import { describe, expect, it } from 'vitest';
import { evaluateCondition, replaceTokensInString, resolvePath } from './template-engine-helpers';

// A `{{#if name}}` / `{{name}}` token in the deck's own text names a data key;
// a name that is only a member of Object.prototype is a missing key, not a truthy value.
const NAMES = ['constructor', '__proto__', 'toString', 'valueOf', 'hasOwnProperty'];

describe('template paths that name a member of Object.prototype', () => {
	const data = { company: { name: 'Acme' }, show: true };
	it('still resolves own keys', () => {
		expect(resolvePath(data, 'company.name')).toBe('Acme');
		expect(evaluateCondition(data, 'show')).toBe(true);
	});
	for (const name of NAMES) {
		it(`treats ${name} as a missing key`, () => {
			expect(resolvePath(data, name)).toBeUndefined();
			expect(resolvePath(data, `company.${name}`)).toBeUndefined();
			expect(evaluateCondition(data, name)).toBe(false);
			expect(evaluateCondition(data, `!${name}`)).toBe(true);
			expect(replaceTokensInString(`{{#if ${name}}}shown{{/if}}`, data)).toBe(
				replaceTokensInString('{{#if notAName}}shown{{/if}}', data),
			);
		});
	}
});
