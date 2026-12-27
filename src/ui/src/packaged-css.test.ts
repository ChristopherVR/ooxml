import { readdirSync, readFileSync } from 'node:fs';
import { join, resolve } from 'node:path';
import { transform } from 'lightningcss';
import { expect, it } from 'vitest';
import { withoutComments } from '../tsup.config';

const SOURCES = resolve(import.meta.dirname);
const sheets = readdirSync(SOURCES, { recursive: true, encoding: 'utf8' }).filter((file) =>
	file.endsWith('.css'),
);
const minified = (filename: string, css: string) =>
	transform({ filename, code: new TextEncoder().encode(css), minify: true }).code.toString();

it('packages every stylesheet without its comments and otherwise unchanged', () => {
	expect(sheets.length).toBeGreaterThan(100);
	for (const file of sheets) {
		const css = readFileSync(join(SOURCES, file), 'utf8');
		const packaged = withoutComments(css);
		expect(packaged, file).not.toContain('/*');
		expect(minified(file, packaged), file).toBe(minified(file, css));
	}
});

it('leaves quoted text alone', () => {
	expect(withoutComments(`a::after { content: "/* x */"; } /* it's */ b { color: red; }`)).toBe(
		`a::after { content: "/* x */"; } b { color: red; }`,
	);
});
