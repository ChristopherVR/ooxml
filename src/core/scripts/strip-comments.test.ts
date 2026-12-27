import { describe, expect, it } from 'vitest';
import { withoutComments } from './strip-comments';

describe('withoutComments', () => {
	it('removes comments on lines of their own', () => {
		const code = 'const a = {\n  // why\n  b: 1,\n  /**\n   * how\n   */\n  c: 2 // kept\n};\n';
		expect(withoutComments(code)).toBe('const a = {\n  b: 1,\n  c: 2 // kept\n};\n');
	});

	it('keeps licences and instructions to tools', () => {
		const code =
			'/*! licence */\n// @license MIT\n//# sourceMappingURL=a.map\n/* @__PURE__ */\nf();\n/* @vite-ignore */\n' +
			'/* turbopackIgnore: true */\n// @__NO_SIDE_EFFECTS__\nfunction g() {}\n' +
			'/* Copyright (c) 2020 A. B. */\n/* SPDX-License-Identifier: MIT */\n';
		expect(withoutComments(code)).toBe(code);
	});

	it('does not reach from one comment over code to the next', () => {
		expect(withoutComments('/* a */\nf();\n/* b */\ng();\n')).toBe('f();\ng();\n');
	});
});
