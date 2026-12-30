/**
 * The Tailwind bindings share a page with the host's own CSS, and most hosts use the same names:
 * `bg-muted` over `--color-muted` is every shadcn/ui page. So their stylesheets may not set a theme
 * token on `:root` (the host's page would take the viewer's colours, or the viewer the host's,
 * depending on which file loads last), and a utility has to read its token where it is used, since
 * the class name is the host's too. The tokens live on the viewer's own roots.
 *
 * This compiles the binding's entry stylesheet with the Tailwind its package builds with. Svelte and
 * vanilla use no Tailwind: their CSS is scoped to their own classes.
 */
import { readFile } from 'node:fs/promises';
import { createRequire } from 'node:module';
import path from 'node:path';

import { VIEWER_SCOPES } from '../../../../../src/ui/scripts/pptx-viewer-preflight.mjs';

const packages = path.resolve(import.meta.dirname, '../..');
const ENTRIES = {
	react: 'pptx-viewer.css',
	vue: 'pptx-vue-viewer.css',
	angular: 'pptx-angular-viewer.css',
};
// The last two read a token directly, which is what makes Tailwind write it to `:root`.
const UTILITIES = [
	'bg-muted',
	'text-primary',
	'border-border',
	'rounded-md',
	'bg-muted/50',
	'bg-[var(--color-accent)]',
	'rounded-(--radius-sm)',
];

async function compiled(binding) {
	const entry = path.join(packages, binding, 'src/styles', ENTRIES[binding]);
	const require = createRequire(entry);
	const { compile } = require('tailwindcss');
	const loadStylesheet = async (id, base) => {
		const file = id.startsWith('.') ? path.resolve(base, id) : require.resolve(id);
		return { path: file, base: path.dirname(file), content: await readFile(file, 'utf8') };
	};
	const { build } = await compile(await readFile(entry, 'utf8'), {
		base: path.dirname(entry),
		loadStylesheet,
	});
	return build(UTILITIES).replace(/\/\*[\s\S]*?\*\//gu, '');
}

/** Every innermost `selector { declarations }`. */
function rules(css) {
	return [...css.matchAll(/([^{};]+)\{([^{}]*)\}/gu)].map(([, selector, body]) => ({
		selector: selector.trim(),
		body,
	}));
}

const TOKEN =
	/--(?:pptx|office|color-(?:background|foreground|card|popover|primary|secondary|muted|accent|destructive|border|input|ring)|radius)\b[\w-]*(?=\s*:)/gu;

async function tokenBlocks(binding) {
	const css = await readFile(path.join(packages, binding, 'src/styles/theme.css'), 'utf8');
	const taught = css.match(/@theme default reference \{([^}]*)\}/u)?.[1] ?? '';
	const set = css.match(/@layer theme \{([\s\S]*?)\n\}/u)?.[1] ?? '';
	return { taught, set };
}

const declarations = (block) =>
	Object.fromEntries(
		[...block.replace(/\/\*[\s\S]*?\*\//gu, '').matchAll(/(--[\w-]+):\s*([^;]+);/gu)].map(
			([, name, value]) => [name, value.replace(/\s+/gu, '')],
		),
	);

/** Declares the suite; call it at the top level of a test file with Vitest's globals on. */
export function describeThemeScope(binding) {
	describe(`${binding} theme tokens on a host page`, () => {
		it('puts none on the page itself', async () => {
			const leaked = rules(await compiled(binding))
				.filter(({ selector }) =>
					/:root|:host|(?:^|,)\s*(?:html|body|\*)\s*(?:,|$)/u.test(selector),
				)
				.flatMap(({ selector, body }) =>
					[...body.matchAll(TOKEN)].map(([token]) => `${selector}: ${token}`),
				);
			expect(leaked).toStrictEqual([]);
		});

		it('reads the token where a utility is used', async () => {
			const css = rules(await compiled(binding));
			const body = (selector) => css.find((rule) => rule.selector === selector)?.body ?? '';
			expect(body('.bg-muted')).toMatch(/background-color: var\(--color-muted, /u);
			expect(body('.text-primary')).toMatch(/color: var\(--color-primary, /u);
			expect(body('.rounded-md')).toMatch(/border-radius: var\(--radius-md, /u);
		});

		it('sets every token the utilities know on the roots of the viewer', async () => {
			const { taught, set } = await tokenBlocks(binding);
			expect(Object.keys(declarations(set)).length).toBeGreaterThan(20);
			expect(declarations(set)).toStrictEqual(declarations(taught));
			for (const scope of VIEWER_SCOPES) expect(set).toContain(scope);
			const css = rules(await compiled(binding));
			expect(css.filter(({ body }) => /--color-muted\s*:/u.test(body))).toHaveLength(1);
		});

		it('sets the same tokens as the other bindings', async () => {
			const expected = await tokenBlocks('react');
			expect(await tokenBlocks(binding)).toStrictEqual(expected);
		});
	});
}
