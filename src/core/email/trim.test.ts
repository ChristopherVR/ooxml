import { expect, it } from 'vitest';
import { oneLine, trimEndOf } from './trim';

it('trims the end only', () => {
	expect(trimEndOf('\n\na\n\n', '\n')).toBe('\n\na');
	expect(trimEndOf('\0\0', '\0')).toBe('');
});

it('makes a name one short line that keeps its letters', () => {
	expect(oneLine('  a\r\n\tb\u00a0\u2003c\u2028d ', 50)).toBe('a b c d');
	expect(oneLine('\u202eexe.\u2066fdp\u200b\u0007\u{e0041}', 50)).toBe('exe.fdp');
	expect(oneLine('a\u2800\u3164\u3164b', 50)).toBe('a b');
	expect(oneLine('می\u200cخواهم 👩\u200d💻', 50)).toBe('می\u200cخواهم 👩\u200d💻');
	expect(oneLine('x'.repeat(60), 50)).toBe(`${'x'.repeat(50)}…`);
	// Not cut inside a character.
	expect(oneLine('😀'.repeat(30), 51)).toBe(`${'😀'.repeat(25)}…`);
	expect(oneLine(`a${' '.repeat(5_000)}b`, 50)).toBe('a…');
});
